"""住所リスト → 郵便番号付与 API

使い方:
  1. 日本郵便「住所の郵便番号（1レコード1行、UTF-8形式）」utf_ken_all.zip を
     https://www.post.japanpost.jp/zipcode/dl/utf-zip.html から取得し、
     展開した utf_ken_all.csv をこのファイルと同じフォルダに置く
     （別の場所なら環境変数 KEN_ALL_PATH で指定）
  2. pip install flask pandas openpyxl
  3. python app.py   → http://localhost:8000

エンドポイント:
  POST /fill   multipart/form-data
      file    : CSV(UTF-8 / Shift_JIS) または Excel(.xlsx)
      column  : 住所の列名（省略時は「住所」を含む列を自動検出）
      format  : csv | xlsx（省略時はアップロードと同じ形式）
    → 「郵便番号」「判定」列を追加したファイルを返す
  GET  /lookup?address=東京都千代田区千代田1-1   → JSON で1件検索
  GET  /health
"""
import bisect
import csv
import io
import os
import re
import unicodedata
import urllib.parse
from collections import defaultdict

import pandas as pd
from flask import Flask, jsonify, request, send_file

KEN_ALL_PATH = os.environ.get(
    "KEN_ALL_PATH", os.path.join(os.path.dirname(os.path.abspath(__file__)), "utf_ken_all.csv")
)

# ---------------------------------------------------------------- 正規化
KANJI_NUM = {"〇": 0, "一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}


def kanji_to_int(s: str) -> int:
    """'二十三' -> 23 程度の簡易変換（丁目・番地レベルで十分）"""
    total, cur = 0, 0
    for ch in s:
        if ch in KANJI_NUM:
            cur = KANJI_NUM[ch]
        elif ch == "十":
            total += (cur or 1) * 10
            cur = 0
        elif ch == "百":
            total += (cur or 1) * 100
            cur = 0
    return total + cur


def normalize(s: str) -> str:
    s = unicodedata.normalize("NFKC", str(s))
    s = re.sub(r"\s+", "", s)
    s = s.replace("ヶ", "ケ").replace("ヵ", "ケ").replace("之", "ノ")
    s = re.sub(r"[‐‑‒–—―−]", "-", s)  # 長音「ー」はカタカナ地名に使われるので変換しない
    # 漢数字＋丁目・条・線・号・番町など → 算用数字（KEN_ALL側も同じ変換をかけるので表記揺れが揃う）
    #   例: 山の手三条→山の手3条、南一条西→南1条西、東十二線→東12線
    s = re.sub(r"([〇一二三四五六七八九十百]+)(丁目|条|線|号|番町|地割)",
               lambda m: f"{kanji_to_int(m.group(1))}{m.group(2)}", s)
    return s


PAREN = re.compile(r"[（(](.*)[）)]")
BLDG_FLOOR = re.compile(r"\d+階|地階・階層不明")


def parse_chome_ranges(note: str):
    """町域の括弧内 '１～１９丁目' '１丁目、３丁目' などから丁目の集合を返す。読めなければ None"""
    note = unicodedata.normalize("NFKC", note)
    note = re.sub(r"(北|南|東|西)$", "", note)  # 「１～１７丁目北」の方角は別に判定する
    if "丁目" not in note:
        return None
    nums = set()
    for part in re.split(r"[、,]", note):
        m = re.fullmatch(r"(\d+)[~〜～](\d+)丁目", part)
        if m:
            nums.update(range(int(m.group(1)), int(m.group(2)) + 1))
            continue
        m = re.fullmatch(r"(\d+)丁目", part)
        if m:
            nums.add(int(m.group(1)))
            continue
        return None  # 番地指定など複雑な条件は丁目判定しない
    return nums or None


def parse_banchi_ranges(note: str):
    """括弧内の番地条件 '１～１００番地' '２、５－１番地' '２００番地以上' を [(下限, 上限)] にする。読めなければ None"""
    note = unicodedata.normalize("NFKC", note or "")
    if "番地" not in note or "丁目" in note:
        return None
    out = []
    for part in re.split(r"[、,]", note.replace("番地", "")):
        part = part.strip()
        m = re.fullmatch(r"(\d+)(?:-\d+)?[~〜～](\d+)(?:-\d+)?", part)
        if m:
            out.append((int(m.group(1)), int(m.group(2))))
            continue
        m = re.fullmatch(r"(\d+)(?:-\d+)?以上", part)
        if m:
            out.append((int(m.group(1)), 10**9))
            continue
        m = re.fullmatch(r"(\d+)(?:-\d+)?(?:[~〜～]\d+)?", part)
        if m:
            out.append((int(m.group(1)), int(m.group(1))))
            continue
        return None
    return out or None


# ---------------------------------------------------------------- 辞書構築
class PostalIndex:
    def __init__(self, path: str):
        # pandas を使わず csv モジュールで読む（無料サーバーのメモリ節約）
        with open(path, encoding="utf-8-sig", newline="") as f:
            rows = self._merge_split_rows([(r[2], r[6], r[7], r[8]) for r in csv.reader(f) if len(r) > 8])

        self.prefs = set()
        self.cities = defaultdict(set)          # pref -> {city}
        self.towns = defaultdict(list)          # (pref, city) -> [(town_norm, zip, chome_set)]
        self.city_default = {}                  # (pref, city) -> zip（以下に掲載がない場合）

        self.all_zips = {r[0] for r in rows}
        bldg_raw = []
        self.buildings = defaultdict(list)      # (pref, city, 町域) -> [(ビル名, 階 or None, zip)]
        for zip7, pref, city, town in rows:
            pref_n, city_n = normalize(pref), normalize(city)
            self.prefs.add(pref_n)
            self.cities[pref_n].add(city_n)
            if town == "以下に掲載がない場合":
                self.city_default[(pref_n, city_n)] = zip7
                continue
            if re.search(r"の次に番地がくる場合|一円$", town):
                base = re.sub(r"の次に番地がくる場合|一円$", "", town)
                town = base if base != city else ""
                if not town:
                    self.city_default.setdefault((pref_n, city_n), zip7)
                    continue
            chome, note = None, ""
            m = PAREN.search(town)
            if m and BLDG_FLOOR.fullmatch(unicodedata.normalize("NFKC", m.group(1))):
                # 高層ビルの階ごとの番号（例: 西新宿新宿センタービル（６階）／（地階・階層不明））
                fm = re.match(r"(\d+)階", unicodedata.normalize("NFKC", m.group(1)))
                bldg_raw.append((pref_n, city_n, normalize(PAREN.sub("", town)),
                                 int(fm.group(1)) if fm else None, zip7))
                continue
            if m:
                note = normalize(m.group(1))
                chome = parse_chome_ranges(m.group(1))
                town = PAREN.sub("", town)
            self.towns[(pref_n, city_n)].append((normalize(town), zip7, chome, note))

        for key in self.towns:  # 長い町域名から先に照合
            self.towns[key].sort(key=lambda t: -len(t[0]))
        # ビル名を「町域」と「ビル名」に分ける（西新宿新宿センタービル → 西新宿 + 新宿センタービル）
        for p_, c_, full, floor, z in bldg_raw:
            town = next((t[0] for t in self.towns.get((p_, c_), []) if t[0] and full.startswith(t[0])
                         and len(full) > len(t[0])), "")
            self.buildings[(p_, c_, town)].append((full[len(town):], floor, z))
        self.size = len(rows)

    @staticmethod
    def _merge_split_rows(records):
        """KEN_ALL は町域名が長いと複数行に分割される（括弧が閉じない行が続く）ので結合する"""
        out, buf = [], None
        for r in records:
            if buf is not None:
                buf[3] += r[3]
                if ")" in unicodedata.normalize("NFKC", r[3]):
                    out.append(tuple(buf))
                    buf = None
                continue
            t = unicodedata.normalize("NFKC", r[3])
            if "(" in t and ")" not in t:
                buf = list(r)
            else:
                out.append(r)
        if buf is not None:
            out.append(tuple(buf))
        return out

    def lookup(self, address: str):
        """戻り値: (郵便番号, 判定, 照合した住所)"""
        a = normalize(address)
        a = re.sub(r"^〒?\d{3}-?\d{4}", "", a)  # 先頭に既存の郵便番号があれば除去

        pref = next((p for p in self.prefs if a.startswith(p)), None)
        if pref:
            rest = a[len(pref):]
            candidates = [pref]
        else:  # 都道府県が省略されている場合
            rest = a
            candidates = list(self.prefs)

        hits = []
        for p in candidates:
            for c in self.cities[p]:
                if rest.startswith(c):
                    hits.append((p, c))
        if not hits:
            return self._lookup_without_ward(candidates, rest)
        # 最長一致の市区町村（「市＋区」を優先）
        maxlen = max(len(c) for _, c in hits)
        hits = [h for h in hits if len(h[1]) == maxlen]
        if len(hits) > 1:
            return "", "要確認(都道府県なしで市区町村が複数)", ""
        p, c = hits[0]
        rest = rest[len(c):]

        r = self._match_town_variants(p, c, rest)
        if r:
            return r
        # 町名が市区町村名と同じで省略されている（磯谷郡蘭越町56 → 蘭越町蘭越町56）
        short = re.sub(r"^.+郡", "", c)
        if re.match(r"\d", rest) and any(t[0] == short for t in self.towns.get((p, c), [])):
            r = self._match_town(p, c, short + rest)
            if r:
                return r[0], "一致(町名を補完)", r[2]
        if (p, c) in self.city_default:
            if rest and not re.match(r"\d", rest):
                # 町名は書かれているが郵便番号簿に載っていない → 日本郵便の「以下に掲載がない場合」の番号が正式
                return self.city_default[(p, c)], "一致(町名の掲載なし)", p + c
            return self.city_default[(p, c)], "市区町村のみ一致", p + c
        return "", "町域が見つからず", p + c

    def _lookup_without_ward(self, candidates, rest):
        """政令指定都市で区が省略された住所（例: 札幌市山の手3条）→ 全区の町域から探す"""
        found = []
        for p in candidates:
            for c in self.cities[p]:
                m = re.match(r"(.+?市)(.+区)$", c)
                if m and rest.startswith(m.group(1)):
                    r = self._match_town_variants(p, c, rest[len(m.group(1)):])
                    if r:
                        found.append(r)
        if not found:
            return "", "見つからず", ""
        best = max(len(r[2]) for r in found)
        found = [r for r in found if len(r[2]) == best]
        zips = sorted({r[0] for r in found})
        if len(zips) == 1:
            return zips[0], found[0][1] + "(区を補完)", found[0][2]
        return zips[0], f"要確認(区の省略で候補複数: {' / '.join(fmt(z) for z in zips)})", found[0][2]

    def _match_town_variants(self, p, c, rest):
        """住所の書き方の違いを順に試す
        1. そのまま
        2. 先頭の「字」「大字」を除く（字潮見 → 潮見、大字港町 → 港町）
        3. 北海道の「条」の省略を補う（大町1-1-30 → 大町1条1-30）
        4. 途中の「字」もすべて除く
        """
        variants = [rest]
        v = re.sub(r"^(大字|字)", "", rest)
        variants.append(v)
        for x in (rest, v):
            variants.append(re.sub(r"^(\D+?)(\d+)-", r"\g<1>\g<2>条", x, count=1))
        variants.append(re.sub(r"大字|字", "", rest))
        best = None
        for i, x in enumerate(dict.fromkeys(variants)):
            r = self._match_town(p, c, x)
            if r and not r[1].startswith("要確認"):
                return r
            best = best or r
        return best

    def _match_building(self, p, c, tname, after):
        """住所にビル名が書かれていれば、そのビル・階の郵便番号を返す"""
        for bname, floor, _ in sorted(self.buildings.get((p, c, tname), []), key=lambda x: -len(x[0])):
            i = after.find(bname)
            if i < 0:
                continue
            tail = after[i + len(bname):]
            fm = re.match(r"-?(\d+)(?:階|F|f)", tail)
            entries = [e for e in self.buildings[(p, c, tname)] if e[0] == bname]
            if fm:
                z = [e[2] for e in entries if e[1] == int(fm.group(1))]
                if z:
                    return z[0], f"一致(ビル: {bname} {fm.group(1)}階)", p + c + tname + bname
            z = [e[2] for e in entries if e[1] is None]
            if z:
                return z[0], f"要確認(ビル: {bname}・階が不明)", p + c + tname + bname
        return None

    def _match_town(self, p, c, rest):
        towns = self.towns.get((p, c), [])
        matched = [t for t in towns if t[0] and rest.startswith(t[0])]
        if not matched:
            return None
        best_len = len(matched[0][0])
        matched = [t for t in matched if len(t[0]) == best_len]
        tname = matched[0][0]
        b = self._match_building(p, c, tname, rest[len(tname):])
        if b:
            return b
        zips = sorted({t[1] for t in matched})
        if len(zips) == 1:
            return zips[0], "一致", p + c + tname
        after = rest[len(tname):]
        # 方角で絞り込み（平和通12-北6-35、本郷通9丁目北4番5号 → 括弧内「…丁目北」の行）
        m = re.match(r"(\d+)(?:丁目)?-?(北|南|東|西)", after)
        if m:
            n, d = int(m.group(1)), m.group(2)
            z = sorted({t[1] for t in matched if t[3].endswith(d) and (t[2] is None or n in t[2])})
            if len(z) == 1:
                return z[0], "一致(丁目判定)", p + c + tname
        # 括弧内の地名で絞り込み（例: 町域（本町） と 住所「…本町…」）
        z = sorted({t[1] for t in matched if t[3]
                    and any(tok and after.startswith(tok) for tok in re.split(r"[、,]", t[3]))})
        if len(z) == 1:
            return z[0], "一致(括弧条件)", p + c + tname
        # 丁目＋番地の指定（例: 八幡（５丁目１番地） と 八幡（その他））
        m = re.match(r"(\d+)(?:丁目|-)(\d+)", after)
        specific = [t for t in matched if re.fullmatch(r"\d+丁目\d+(?:[~～]\d+)?番地", t[3])]
        if specific:
            hit = set()
            if m:
                ch, bn = int(m.group(1)), int(m.group(2))
                for t in specific:
                    mm = re.fullmatch(r"(\d+)丁目(\d+)(?:[~～](\d+))?番地", t[3])
                    if int(mm.group(1)) == ch and int(mm.group(2)) <= bn <= int(mm.group(3) or mm.group(2)):
                        hit.add(t[1])
            if len(hit) == 1:
                return hit.pop(), "一致(番地判定)", p + c + tname
            other = {t[1] for t in matched if re.search(r"その他|以外|除く", t[3])}
            if not hit and len(other) == 1:
                return other.pop(), "一致(番地判定)", p + c + tname
        # 番地の範囲で絞り込み（例: 町域（１～１００番地）、（２００番地以上）、（その他））
        m = re.match(r"(\d+)", after)
        if m:
            n = int(m.group(1))
            inside, other = set(), set()
            for t in matched:
                rng = parse_banchi_ranges(t[3])
                if rng is None:
                    if re.search(r"その他|以外|除く", t[3]):
                        other.add(t[1])
                    continue
                if any(lo <= n <= hi for lo, hi in rng):
                    inside.add(t[1])
            if len(inside) == 1:
                return inside.pop(), "一致(番地判定)", p + c + tname
            if not inside and len(other) == 1:
                return other.pop(), "一致(番地判定)", p + c + tname
        # 丁目で絞り込み
        m = re.match(r"(\d+)(?:丁目|-|$)", after)
        if m:
            n = int(m.group(1))
            z = sorted({t[1] for t in matched if t[2] and n in t[2]})
            if len(z) == 1:
                return z[0], "一致(丁目判定)", p + c + tname
        # 括弧の条件がない行が1つだけ → 条件に当てはまらない住所はその番号（例: 瀬棚区本町 と 瀬棚区本町（１区））
        bare = sorted({t[1] for t in matched if not t[3]})
        if len(bare) == 1:
            return bare[0], "一致", p + c + tname
        plain = sorted({t[1] for t in matched if t[2] is None})
        if len(plain) == 1:
            return plain[0], "要確認(候補複数)", p + c + tname
        return zips[0], f"要確認(候補: {' / '.join(zips)})", p + c + tname


# ---------------------------------------------------------------- 大口事業所
JIGYOSYO_PATH = os.environ.get(
    "JIGYOSYO_PATH", os.path.join(os.path.dirname(os.path.abspath(__file__)), "jigyosyo.csv")
)

CORP_WORDS = [
    "株式会社", "有限会社", "合同会社", "合資会社", "合名会社", "相互会社",
    "一般社団法人", "公益社団法人", "一般財団法人", "公益財団法人", "社会福祉法人", "医療法人社団",
    "医療法人財団", "医療法人", "学校法人", "宗教法人", "特定非営利活動法人", "独立行政法人",
    "国立大学法人", "地方独立行政法人", "NPO法人",
    "(株)", "(有)", "(合)", "(社)", "(財)", "(医)", "(学)", "(福)", "㈱", "㈲",
]


def normalize_name(s: str) -> str:
    s = unicodedata.normalize("NFKC", str(s)).upper()
    s = re.sub(r"[\s・,.、。]", "", s)
    for w in CORP_WORDS:
        s = s.replace(unicodedata.normalize("NFKC", w).upper(), "")
    return s


def banchi_key(s: str) -> str:
    """'1丁目1番1号' と '1-1-1' を同じ形にそろえる（番地の比較用）"""
    s = normalize(s)
    s = re.sub(r"丁目|番地|番|の", "-", s)
    s = s.replace("号", "")
    s = re.sub(r"-+", "-", s).strip("-")
    return s


BRANCH_SUFFIX = re.compile(
    r".{0,10}?(本店|本社|支店|支社|営業所|営業部|事業所|事務所|出張所|工場|製作所|研究所|センター|"
    r"本部|支部|分室|店|館|病院|キャンパス)")


class OfficeIndex:
    """日本郵便「大口事業所等個別番号データ」(jigyosyo.csv)。会社名＋住所の両方が一致したときだけ使う"""

    def __init__(self, path: str):
        self.by_name = defaultdict(list)  # 正規化した会社名 -> [(住所キー, 番地キー, 郵便番号, 表示名)]
        self.all_zips = set()             # 事業所データに出てくる全番号（廃止分含む）
        self.by_zip = defaultdict(list)   # 郵便番号 -> [(都道府県, 市区町村+町域, 番地キー, 表示名)]
        self._sorted_keys = None          # 前方一致用（初回検索時に作成）
        self.size = 0
        if not path or not os.path.exists(path):
            return
        with open(path, "rb") as f:
            raw = f.read()
        for enc in ("utf-8-sig", "cp932"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        for r in csv.reader(io.StringIO(text)):
            if len(r) < 13:
                continue
            name, pref, city, town, banchi, zip7, kind, fix = r[2], r[3], r[4], r[5], r[6], r[7], r[10], r[12]
            self.all_zips.add(zip7)
            if fix == "5":  # 廃止分は除外
                continue
            key = normalize_name(name)
            if not key:
                continue
            town = PAREN.sub("", town)
            pobox = kind == "1"  # 私書箱の番号（番地欄の括弧内に「〇〇郵便局私書箱第N号」）
            banchi = re.sub(r"[（(].*?[）)]", "", banchi)
            disp = name + ("・私書箱" if pobox else "")
            self.by_name[key].append(
                (normalize(pref), normalize(city) + normalize(town), banchi_key(banchi), zip7, disp, pobox)
            )
            self.by_zip[zip7].append(self.by_name[key][-1][:3] + (disp,))
            self.size += 1

    @staticmethod
    def _address_fits(entry, address):
        pref, city_town, banchi = entry[0], entry[1], entry[2]
        a = re.sub(r"^〒?\d{3}-?\d{4}", "", normalize(address))
        if a.startswith(pref + city_town):
            rest = a[len(pref + city_town):]
        elif a.startswith(city_town):
            rest = a[len(city_town):]
        else:
            return None
        rk = banchi_key(rest)
        if banchi and re.match(r"\d", rk) and not (rk.startswith(banchi) or banchi.startswith(rk)):
            return None
        return rk

    def verify_zip(self, zip7, address):
        """既存の郵便番号が、この住所の企業郵便番号として登録されていれば登録名を返す"""
        for e in self.by_zip.get(zip7, ()):
            if self._address_fits(e, address) is not None:
                return e[3]
        return None

    def _name_candidates(self, name):
        """完全一致に加えて、支店・本店などの違いだけの登録もすべて候補にする
        （「奥村組」→「奥村組」「奥村組東北支店」「奥村組大阪本社」…。どれかは住所で絞り込む）"""
        key = normalize_name(name)
        out = list(self.by_name.get(key, []))
        if len(key) < 3:
            return out
        if self._sorted_keys is None:
            self._sorted_keys = sorted(self.by_name)
        # 登録名のほうが長い（奥村組 → 奥村組東北支店）：ソート済みの名前から二分探索
        i = bisect.bisect_right(self._sorted_keys, key)
        while i < len(self._sorted_keys) and self._sorted_keys[i].startswith(key):
            k = self._sorted_keys[i]
            if BRANCH_SUFFIX.fullmatch(k[len(key):]):
                out.extend(self.by_name[k])
            i += 1
        # 入力のほうが長い（奥村組東北支店 → 奥村組）：入力の先頭部分を辞書で引く
        for n in range(3, len(key)):
            k = key[:n]
            if k in self.by_name and BRANCH_SUFFIX.fullmatch(key[n:]):
                out.extend(self.by_name[k])
        return out

    def lookup(self, name: str, address: str):
        """戻り値: (郵便番号, 判定, 照合した事業所名) または None"""
        if not self.size or not str(name).strip() or not str(address).strip():
            return None
        entries = self._name_candidates(name)
        if not entries:
            return None
        a = normalize(address)
        a = re.sub(r"^〒?\d{3}-?\d{4}", "", a)
        hits = []
        for e in entries:
            rk = self._address_fits(e, address)  # 住所が違う・番地が食い違う → 対象外
            if rk is None:
                continue
            hits.append((e[2], e[3], e[4], rk, e[5]))
        if not hits:
            return None
        if any(not h[4] for h in hits):  # 通常の個別番号があれば私書箱より優先
            hits = [h for h in hits if not h[4]]
        zips = sorted({h[1] for h in hits})
        if len(zips) == 1:
            return zips[0], f"企業郵便番号（{hits[0][2]}）", hits[0][2]
        # 同じ会社・同じ町に複数の番号 → 番地で絞り込む
        exact = sorted({h[1] for h in hits if h[0] and h[3].startswith(h[0])})
        if len(exact) == 1:
            return exact[0], f"企業郵便番号（{hits[0][2]}）", hits[0][2]
        if hits[0][3] and re.match(r"\d", hits[0][3]):
            return None  # 番地まで書かれているのにどの事業所とも合わない → 一般の郵便番号へ
        return zips[0], f"要確認(企業郵便番号の候補: {' / '.join(fmt(z) for z in zips)})", hits[0][2]


NAME_COL_KEYS = ["会社名", "企業名", "法人名", "社名", "事業所名", "団体名", "取引先", "得意先", "顧客名", "送付先",
                 "名称", "宛名", "名前", "氏名",
                 "company", "name"]


def detect_name_column(df, requested, address_col):
    if requested:
        if requested not in df.columns:
            raise ValueError(f"列 '{requested}' がありません。列: {list(df.columns)}")
        return requested
    for k in NAME_COL_KEYS:  # 優先度順
        for c in df.columns:
            if c != address_col and k in unicodedata.normalize("NFKC", str(c)).lower():
                return c
    return None


def fmt(z: str) -> str:
    return f"{z[:3]}-{z[3:]}" if len(z) == 7 else z


# ---------------------------------------------------------------- 入出力
def read_table(fs):
    name = (fs.filename or "").lower()
    data = fs.read()
    if name.endswith((".xlsx", ".xlsm", ".xls")):  # 全シートを読む
        sheets = pd.read_excel(io.BytesIO(data), dtype=str, sheet_name=None)
        return {k: v.fillna("") for k, v in sheets.items()}, "xlsx"
    for enc in ("utf-8-sig", "cp932"):
        try:
            return {"Sheet1": pd.read_csv(io.BytesIO(data), dtype=str, encoding=enc).fillna("")}, "csv"
        except UnicodeDecodeError:
            continue
    raise ValueError("CSVの文字コードを判定できませんでした（UTF-8 か Shift_JIS にしてください）")


def detect_column(df, requested):
    if requested:
        if requested not in df.columns:
            raise ValueError(f"列 '{requested}' がありません。列: {list(df.columns)}")
        return requested
    for c in df.columns:
        if "住所" in str(c) or str(c).lower() in ("address", "addr"):
            return c
    if len(df.columns) == 1:
        return df.columns[0]
    raise ValueError(f"住所の列が判別できません。column パラメータで指定してください。列: {list(df.columns)}")


ZIP_COL_NAMES = {"郵便番号", "〒", "郵便", "zip", "zipcode", "zip_code", "postal_code", "postcode", "postalcode"}


def find_zip_column(df, exclude=None):
    for c in df.columns:
        if c == exclude:
            continue
        key = unicodedata.normalize("NFKC", str(c)).strip().lower().replace(" ", "")
        if key in ZIP_COL_NAMES or key.startswith("郵便番号"):
            return c
    return None


def clean_zip(v) -> str:
    """'〒100-0001' '1000001' '600042'(Excelで先頭0が消えた) → '1000001'。郵便番号でなければ ''"""
    d = re.sub(r"\D", "", unicodedata.normalize("NFKC", str(v)))
    if len(d) == 6:
        d = "0" + d
    return d if len(d) == 7 else ""


MAX_ROWS = int(os.environ.get("MAX_ROWS", 20000))

UPLOAD_PAGE = """<!DOCTYPE html>
<html lang="ja"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>住所に郵便番号をつける</title>
<style>
 body{font-family:system-ui,"Hiragino Sans","Noto Sans JP",sans-serif;max-width:560px;margin:40px auto;padding:0 20px;color:#222;line-height:1.7}
 h1{font-size:1.4rem}
 label.col{display:block;margin:18px 0 12px}
 input[type=text]{width:100%;padding:8px;box-sizing:border-box;margin-top:4px;border:1px solid #bbb;border-radius:6px}
 #drop{border:2px dashed #aaa;border-radius:14px;padding:44px 20px;text-align:center;background:#fafafa;cursor:pointer;transition:.15s}
 #drop.over{border-color:#c8102e;background:#fff1f3}
 #drop.busy{opacity:.6;pointer-events:none}
 #drop .big{font-size:1.1rem;font-weight:600} #drop .sub{color:#666;font-size:.9rem}
 #file{display:none} #msg{margin-top:14px;min-height:1.5em} #msg.err{color:#c8102e} small{color:#666}
</style></head><body>
<h1>住所リストに郵便番号をつける</h1>
<p>CSV または Excel をアップロードすると、「郵便番号」「判定」列を追加した Excel が返ってきます。会社名の列があれば、大口事業所の個別郵便番号も反映します。</p>
<label class="col">住所の列名（空欄なら自動検出）
 <input type="text" id="column" placeholder="例：住所"></label>
<label class="col">会社名の列名（空欄なら自動検出・大口事業所の個別番号に使用）
 <input type="text" id="name_column" placeholder="例：会社名"></label>
<div id="drop" role="button" tabindex="0">
 <div class="big">ここにファイルをドラッグ＆ドロップ</div>
 <div class="sub">またはクリックしてファイルを選択（.csv / .xlsx）</div>
 <input type="file" id="file" accept=".csv,.xlsx,.xls">
</div>
<div id="msg"></div>
<p><small>最大10MB・20,000行まで。データは日本郵便の郵便番号データを使用しています。アップロードしたファイルはサーバーに保存されません。</small></p>
<script>
const drop = document.getElementById('drop'), input = document.getElementById('file'), msg = document.getElementById('msg');
const show = (t, err) => { msg.textContent = t; msg.className = err ? 'err' : ''; };

drop.addEventListener('click', () => input.click());
drop.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
// スマホ（特にAndroid）では送信前に選択欄を空にするとファイルが読めなくなるので、変換が終わってから空にする
input.addEventListener('change', async () => { if (input.files[0]) await convert(input.files[0]); input.value = ''; });

['dragenter', 'dragover'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', e => {
  const files = e.dataTransfer.files;
  if (!files.length) return;
  if (files.length > 1) show('1つずつドロップしてください（最初のファイルを変換します）', true);
  convert(files[0]);
});
// 枠の外にドロップしてもブラウザがファイルを開かないようにする
['dragover', 'drop'].forEach(ev => window.addEventListener(ev, e => e.preventDefault()));

async function convert(file) {
  if (!/\\.(csv|xlsx|xls)$/i.test(file.name)) { show('CSV か Excel ファイルを選んでください', true); return; }
  if (file.size > 10 * 1024 * 1024) { show('ファイルが大きすぎます（10MBまで）', true); return; }
  drop.classList.add('busy'); show('「' + file.name + '」を読み込み中…');
  let data;
  try {
    data = await file.arrayBuffer();  // 先に端末からすべて読み込む（Googleドライブ上のファイルなども確実に送れる）
  } catch (err) {
    drop.classList.remove('busy');
    show('ファイルを読み込めませんでした。端末に保存してから選び直してください。', true); return;
  }
  const fd = new FormData();
  fd.append('file', new Blob([data], {type: file.type || 'application/octet-stream'}), file.name);
  fd.append('column', document.getElementById('column').value);
  fd.append('name_column', document.getElementById('name_column').value);
  drop.classList.add('busy'); show('「' + file.name + '」を変換中…');
  try {
    const r = await fetch('/fill', {method: 'POST', body: fd});
    if (!r.ok) { const j = await r.json().catch(() => ({})); throw new Error(j.error || ('エラー ' + r.status)); }
    const blob = await r.blob();
    const cd = r.headers.get('Content-Disposition') || '';
    const name = decodeURIComponent((cd.match(/filename\\*=UTF-8''([^;]+)/) || [, '郵便番号付き.xlsx'])[1]);
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; a.click();
    const done = decodeURIComponent(r.headers.get('X-Sheets-Done') || '');
    const skipped = decodeURIComponent(r.headers.get('X-Sheets-Skipped') || '');
    show('ダウンロードしました：' + name
      + (done.includes('、') ? '（処理したシート：' + done + '）' : '')
      + (skipped ? '／住所の列がないのでそのまま残したシート：' + skipped : ''));
  } catch (err) {
    show(err.message === 'Failed to fetch' || err.name === 'TypeError'
      ? 'サーバーにつながりませんでした。1分ほど待ってからもう一度お試しください（サーバーが起動中の場合があります）。'
      : err.message, true);
  }
  drop.classList.remove('busy');
}
</script></body></html>"""


def create_app(index_path=KEN_ALL_PATH, office_path=JIGYOSYO_PATH):
    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024  # 公開サーバーなので10MBまで
    index = PostalIndex(index_path)
    offices = OfficeIndex(office_path)

    def lookup_one(address, name=""):
        if not str(address).strip():
            return "", "空欄", ""
        r = offices.lookup(name, address) if name else None
        return r or index.lookup(address)

    @app.get("/")
    def home():
        return UPLOAD_PAGE

    @app.errorhandler(413)
    def too_large(_):
        return jsonify(error="ファイルが大きすぎます（10MBまで）"), 413

    @app.get("/robots.txt")
    def robots():
        return "User-agent: *\nAllow: /\n", 200, {"Content-Type": "text/plain"}

    @app.get("/health")
    def health():
        return {"status": "ok", "records": index.size, "office_records": offices.size}

    @app.get("/lookup")
    def lookup():
        addr = request.args.get("address", "")
        if not addr:
            return jsonify(error="address を指定してください"), 400
        z, status, matched = lookup_one(addr, request.args.get("name", ""))
        return jsonify(address=addr, postal_code=fmt(z), status=status, matched=matched)

    @app.get("/debug/office")
    def debug_office():
        """事業所データの登録内容を確認する（例: /debug/office?name=ユアテック）"""
        name = request.args.get("name", "")
        pref = normalize(request.args.get("pref", ""))
        key = normalize_name(name)
        out = []
        if key:
            for k, entries in offices.by_name.items():
                if key in k:
                    for e in entries:
                        if pref and not e[0].startswith(pref):
                            continue
                        out.append({"name": e[4], "pref": e[0], "city_town": e[1], "banchi": e[2], "zip": e[3]})
        out.sort(key=lambda x: (x["pref"], x["city_town"]))
        return jsonify(query=name, pref=pref, count=len(out), entries=out[:500])

    @app.get("/debug/zip")
    def debug_zip():
        """郵便番号から登録内容を確認する（例: /debug/zip?zip=983-8622）"""
        z = clean_zip(request.args.get("zip", ""))
        office = [{"name": e[3], "pref": e[0], "city_town": e[1], "banchi": e[2]} for e in offices.by_zip.get(z, [])]
        general = [f"{p}{c}{t[0]}" for (p, c), ts in index.towns.items() for t in ts if t[1] == z]
        general += [f"{p}{c}（以下に掲載がない場合）" for (p, c), zz in index.city_default.items() if zz == z]
        general += [f"{p}{c}{t}{b}（{f or '地階・階層不明'}階）" for (p, c, t), bs in index.buildings.items()
                    for b, f, zz in bs if zz == z]
        return jsonify(zip=fmt(z), office_entries=office, address_entries=general)

    @app.get("/debug/raw")
    def debug_raw():
        """取り込んだCSVファイルの生の行を検索する（例: /debug/raw?q=9838622 や ?q=ユアテック）"""
        q = request.args.get("q", "").strip()
        out = {}
        for label, path in (("jigyosyo", office_path), ("ken_all", index_path)):
            info = {"path": path, "exists": bool(path) and os.path.exists(path)}
            if info["exists"]:
                with open(path, "rb") as f:
                    raw = f.read()
                info["bytes"] = len(raw)
                for enc in ("utf-8-sig", "cp932"):
                    try:
                        text = raw.decode(enc)
                        info["encoding"] = enc
                        break
                    except UnicodeDecodeError:
                        text = raw.decode("utf-8", "replace")
                        info["encoding"] = "unknown"
                lines = text.splitlines()
                info["lines"] = len(lines)
                info["first_lines"] = lines[:3]
                if q:
                    qs = {q, q.replace("-", ""), unicodedata.normalize("NFKC", q)}
                    info["matches"] = [l for l in lines if any(x and x in l for x in qs)][:50]
            out[label] = info
        out["office_records_loaded"] = offices.size
        return jsonify(out)

    def fill_sheet(df, col, name_col):
        names = df[name_col] if name_col is not None else [""] * len(df)
        results = [lookup_one(a, n) for a, n in zip(df[col], names)]
        zip_col = find_zip_column(df, exclude=col)
        if zip_col is None:
            pos = list(df.columns).index(col)
            df.insert(pos, "郵便番号", [fmt(r[0]) for r in results])
            df["判定"] = [r[1] for r in results]
        else:
            # 既存の郵便番号列：空欄だけ埋め、入っている値は住所と照合する
            new_zips, statuses = [], []
            for existing, addr, (z, status, _) in zip(df[zip_col], df[col], results):
                cur = clean_zip(existing)
                office = offices.verify_zip(cur, addr) if cur and cur != z else None
                if office:
                    new_zips.append(existing)
                    statuses.append(f"既存値と一致（企業郵便番号: {office}）")
                elif not cur:
                    new_zips.append(fmt(z))
                    statuses.append(status)
                elif not z or status.startswith("要確認") or status == "市区町村のみ一致":
                    new_zips.append(existing)
                    statuses.append("照合不可")
                elif cur == z:
                    new_zips.append(existing)
                    m = re.match(r"企業郵便番号（(.*)）$", status)
                    statuses.append(f"既存値と一致（企業郵便番号: {m.group(1)}）" if m else "既存値と一致")
                elif status.startswith("企業郵便番号") and index.lookup(addr)[0] == cur:
                    new_zips.append(existing)
                    statuses.append(f"既存値は一般の郵便番号（企業郵便番号は {fmt(z)}）")
                elif cur not in index.all_zips and cur not in offices.all_zips:
                    new_zips.append(existing)
                    statuses.append(f"要確認（既存値は日本郵便のデータにない番号。住所からは {fmt(z)}）")
                else:
                    new_zips.append(existing)
                    statuses.append(f"既存値と不一致（住所からは {fmt(z)}）")
            df[zip_col] = new_zips
            df["判定"] = statuses
        return df

    @app.post("/fill")
    def fill():
        if "file" not in request.files:
            return jsonify(error="file を multipart/form-data で送ってください"), 400
        fs = request.files["file"]
        col_req = request.form.get("column") or request.args.get("column")
        name_req = request.form.get("name_column") or request.args.get("name_column")
        try:
            sheets, kind = read_table(fs)
        except ValueError as e:
            return jsonify(error=str(e)), 400
        total = sum(len(df) for df in sheets.values())
        if total > MAX_ROWS:
            return jsonify(error=f"1回のアップロードは{MAX_ROWS}行までです（全シートで{total}行ありました）"), 400

        # シートごとに住所列を探して処理する。住所列のないシート（集計表・メモなど）はそのまま残す
        done, skipped = [], []
        for sheet_name, df in sheets.items():
            if df.empty:
                skipped.append(sheet_name)
                continue
            try:
                col = detect_column(df, col_req)
                name_col = detect_name_column(df, name_req, col)
            except ValueError:
                skipped.append(sheet_name)
                continue
            sheets[sheet_name] = fill_sheet(df, col, name_col)
            done.append(sheet_name)
        if not done:
            first = next(iter(sheets.values()))
            return jsonify(error="住所の列が見つかるシートがありませんでした。住所の列名を指定してください。"
                                 f"（1枚目のシートの列: {list(first.columns)}）"), 400

        out_kind = (request.form.get("format") or request.args.get("format") or "xlsx").lower()
        base = os.path.splitext(fs.filename or "addresses")[0]
        buf = io.BytesIO()
        if out_kind == "xlsx" or len(sheets) > 1:  # 複数シートはCSVにできないのでExcelで返す
            with pd.ExcelWriter(buf, engine="openpyxl") as xw:
                for sheet_name, df in sheets.items():
                    df.to_excel(xw, sheet_name=str(sheet_name)[:31], index=False)
            mime, ext = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "xlsx"
        else:
            buf.write(next(iter(sheets.values())).to_csv(index=False).encode("utf-8-sig"))  # Excelで文字化けしないBOM付き
            mime, ext = "text/csv; charset=utf-8", "csv"
        buf.seek(0)
        resp = send_file(buf, mimetype=mime, as_attachment=True, download_name=f"{base}_郵便番号付き.{ext}")
        # 処理したシート・そのまま残したシートを画面に表示するためのヘッダー
        resp.headers["X-Sheets-Done"] = urllib.parse.quote("、".join(map(str, done)))
        resp.headers["X-Sheets-Skipped"] = urllib.parse.quote("、".join(map(str, skipped)))
        return resp

    return app


if __name__ == "__main__":
    create_app().run(host="0.0.0.0", port=int(os.environ.get("PORT", 8000)))
