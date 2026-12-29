#!/usr/bin/env python3
"""
ステロイド外用薬ランク（調剤ツールの1つ。別のアプリ）が読みに行く製品一覧を作る。

  入力  latest.xlsx        … 医療用医薬品供給状況のExcel（品名・会社・区分）
        gaiyo_latest.xlsx  … 薬価基準収載品目リスト「3．外用薬」（経過措置の期限）
        snapshot.json      … 基準日と、出荷対応・出荷量の状態
  出力  steroid-products.json（公開フォルダへは update.yml が写す）

厚労省へはアクセスしない。取得済みのファイルから作るだけ。
載せるのは厚労省の公開情報だけで、薬局の採用薬・在庫・薬価は含めない。
強さのランクはここでは決めない（ランク表は calc-tool の steroid/ranks.js にある）。

形  {"v":1, "asOf":基準日, "listFile":薬価リストのファイル名, "items":[…]}
    items  y=YJコード g=ranks.js の id n=品名 m=製造販売業者 t=区分
           s=出荷対応（0通常 1限定 2停止）
           v=出荷量（0増加 1通常 2減少 3停止 4薬価削除予定） e=経過措置の期限
    どの成分にも当てはまらない製品（新しい成分・濃度）は g を空にし、
    i=成分名 c=規格 を付ける。アプリは「ランク未確認」として表示する。

終了コード  0 = 作った  1 = 異常（前の一覧をそのまま残す）
"""
import json
import os
import re
import sys
import unicodedata

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "steroid-products.json")
# 件数がこの範囲を外れたり、前回から大きく変わったりしたら、様式が変わった可能性があるので更新しない
MIN_ITEMS, MAX_ITEMS, MAX_CHANGE = 100, 300, 0.20

# YJコードの先頭7桁 → ranks.js の id。濃度や剤形で分かれるものは group_of() で決める
BY_YJ7 = {
    "2646713": "cbp", "2646723": "dfa", "2646731": "mf", "2646730": "bbp", "2646708": "fcn",
    "2646703": "bdp", "2646725": "dfp", "2646718": "amc", "2646700": "dfv", "2646721": "hbp",
    "2646729": "ddp", "2646726": "dxp", "2646724": "dxv", "2646701": "bmv", "2646709": "fca",
    "2646720": "pva", "2646705": "tac", "2646727": "acm", "2646722": "cbb", "2646717": "hcb",
    "2646704": "dex", "2649801": "dex", "2646712": "psl",
    "2699802": "c-dov", "2699804": "c-mar", "2647709": "c-vg", "264780A": "c-vg", "2647708": "c-bn",
    "2647707": "c-ff", "2649852": "c-ex", "2647705": "c-tc", "2649800": "c-eh", "2649866": "c-rc",
    "1315705": "psa-e", "1319812": "c-rda", "1319807": "c-nm", "1315700": "dex-e",
}
# ランク表の濃度。先頭4桁が 2646（単剤）の製品は、規格の濃度がこれと同じか確かめる
CONC = {
    "cbp": "0.05%", "dfa": "0.05%", "mf": "0.1%", "bbp": "0.05%", "fcn": "0.05%", "bdp": "0.064%",
    "dfp": "0.05%", "amc": "0.1%", "dfv": "0.1%", "hbp": "0.1%", "ddp": "0.3%", "dxp": "0.1%",
    "dxv": "0.12%", "bmv": "0.12%", "fca": "0.025%", "pva": "0.3%", "tac": "0.1%", "acm": "0.1%",
    "cbb": "0.05%", "hcb": "0.1%", "dex": "0.1%", "dex05": "0.05%", "psl": "0.5%", "fca01": "0.01%",
}
STEROID = re.compile(
    r"クロベタゾ|ジフロラゾン|モメタゾン|ベタメタゾン|フルオシノ|ジフルプレド|アムシノ|コルトロン|コルチゾン|"
    r"デプロドン|デキサメタゾン|プレドニゾロン|トリアムシノロン|アルクロメタゾン|フルドロキシ|ハルシノニド|"
    r"ベクロメタゾン|ブデソニド|フルチカゾン|混合死菌"
)
TYPE = {"1": "先発", "4": "先発", "3": "準先発", "2": "後発", "5": "その他"}


def log(m):
    print(m, flush=True)


def norm(v):
    return " ".join(unicodedata.normalize("NFKC", "" if v is None else str(v)).split())


def read_rows(name):
    wb = openpyxl.load_workbook(os.path.join(HERE, name), read_only=True, data_only=True)
    try:
        return [[norm(c) for c in r] for r in wb.worksheets[0].iter_rows(values_only=True)]
    finally:
        wb.close()


def in_scope(yj):
    """皮膚に塗る・貼るもの（264・269）と眼軟膏（131 の M）。
    吸入・点鼻・口腔用・坐剤・注腸・点眼液・痔の薬は対象外"""
    return yj[:3] in ("264", "269") or (yj[:3] == "131" and yj[7] == "M")


def group_of(yj, spec):
    g = BY_YJ7.get(yj[:7], "")
    if g == "dex" and yj[:4] == "2646" and spec.startswith("0.05%"):
        return "dex05"
    if g == "fca" and spec.startswith("0.01%"):
        return "fca01"
    if g == "ddp" and yj[7] == "S":
        return "ddp-t"
    if yj[:4] == "2646" and g and not spec.startswith(CONC[g]):
        return ""   # 表にない濃度。推測でランクに入れない
    return g


def read_expiry():
    rows = read_rows("gaiyo_latest.xlsx")
    for hi, r in enumerate(rows[:30]):
        h = [c.replace(" ", "") for c in r]
        if "薬価基準収載医薬品コード" in h and "経過措置による使用期限" in h:
            c_code, c_exp = h.index("薬価基準収載医薬品コード"), h.index("経過措置による使用期限")
            break
    else:
        raise ValueError("外用薬のExcelに必要な列が見つかりません")
    out = {}
    for r in rows[hi + 1:]:
        m = re.match(r"R(\d+)\.(\d+)\.(\d+)まで", r[c_exp]) if len(r) > c_exp else None
        if m:
            out[r[c_code]] = "%04d-%02d-%02d" % (2018 + int(m[1]), int(m[2]), int(m[3]))
    return out


def read_prev():
    try:
        with open(OUT, encoding="utf-8") as f:
            return json.load(f)["items"]
    except (OSError, ValueError, KeyError):
        return []


def build():
    with open(os.path.join(HERE, "snapshot.json"), encoding="utf-8") as f:
        snap = json.load(f)
    if not re.match(r"^\d{4}-\d{2}-\d{2}$", str(snap.get("date"))):
        raise ValueError("snapshot.json の基準日が読めません")
    try:
        with open(os.path.join(HERE, "prices.json"), encoding="utf-8") as f:
            list_file = json.load(f)["files"]["外用薬"]["name"]
    except (OSError, ValueError, KeyError):
        list_file = ""
    try:
        expiry = read_expiry()
    except Exception as e:   # 期限が読めなくても一覧は作る。期限は前回の分を使う
        log(f"::warning::経過措置の期限を読めませんでした（前回の期限を使います）: {e}")
        expiry = {i["y"]: i["e"] for i in read_prev() if "e" in i}

    rows = read_rows("latest.xlsx")
    for hi, r in enumerate(rows[:20]):
        if any(c.startswith("5YJ") for c in r):   # 「⑤YJコード」は NFKC で「5YJコード」になる
            break
    else:
        raise ValueError("供給状況のExcelに必要な列が見つかりません")

    def col(n):
        for i, c in enumerate(rows[hi]):
            if re.match(r"%d(?!\d)" % n, c):
                return i
        raise ValueError(f"供給状況のExcelに{n}番の列がありません")

    c_kind, c_ing, c_spec, c_yj, c_name, c_maker, c_type = (col(n) for n in (1, 3, 4, 5, 6, 7, 8))
    items, unknown = [], []
    for r in rows[hi + 1:]:
        if len(r) <= c_type:
            continue
        yj, ing, spec, name = r[c_yj], r[c_ing], r[c_spec], r[c_name]
        if "外用" not in r[c_kind] or not re.match(r"^[0-9A-Z]{12}$", yj) or not in_scope(yj):
            continue
        if not STEROID.search(ing + name):
            continue
        g = group_of(yj, spec)
        it = {"y": yj, "g": g, "n": name, "m": r[c_maker], "t": TYPE.get(r[c_type][:1], ""),
              "s": snap["sc"][yj], "v": snap["vc"][yj]}
        if yj in expiry:
            it["e"] = expiry[yj]
        if not g:
            it["i"], it["c"] = ing, spec
            unknown.append(f"{name}（{yj}）")
        items.append(it)

    order = {"先発": 0, "準先発": 1, "その他": 2, "後発": 3, "": 4}
    form = {"M": 0, "N": 1, "Q": 2, "R": 3, "S": 4}
    items.sort(key=lambda i: (i["g"], order[i["t"]], re.split("軟膏|クリーム|ローション", i["n"])[0],
                              form.get(i["y"][7], 9), i["n"], i["y"]))
    return {"v": 1, "asOf": snap["date"], "listFile": list_file, "items": items}, unknown


def main():
    try:
        data, unknown = build()
        n = len(data["items"])
        if not MIN_ITEMS <= n <= MAX_ITEMS:
            raise ValueError(f"件数が想定外です: {n}")
        prev = len(read_prev())
        if prev and abs(n - prev) > prev * MAX_CHANGE:
            raise ValueError(f"件数が大きく変わりました（{prev} → {n}）")
    except Exception as e:   # 様式変更などでは前の一覧を残す
        log(f"::warning::ステロイド外用薬の一覧を作れませんでした（前の一覧を残します）: {type(e).__name__}: {e}")
        return 1

    if unknown:
        log("::warning::ランク表にない外用ステロイドがあります。calc-tool の steroid/ranks.js と "
            "make_steroid_list.py の BY_YJ7 に追加してください: " + "、".join(unknown))
    body = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace('{"y"', '\n{"y"') + "\n"
    tmp = OUT + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(body)
    os.replace(tmp, OUT)
    log(f"ステロイド外用薬の一覧を作りました（{n}製品、{data['asOf']}時点）。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
