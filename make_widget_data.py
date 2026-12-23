#!/usr/bin/env python3
"""
スマホのホーム画面ウィジェットが読みに行く「直近の変化」の小さなファイルを作る。

  入力  snapshot.json … 状態が変わった日の記録（hist＝出荷対応、vhist＝出荷量）
        latest.xlsx   … 医療用医薬品供給状況のExcel（品名とメーカー名だけを使う）
  出力  public/widget-changes.json（引数で変更可）

厚労省へはアクセスしない。取得済みのファイルから作るだけ。
載せるのは厚労省の公開情報だけで、薬局の採用薬や在庫は含めない
（どの薬が採用薬かは、非公開のウィジェット側だけが持つ）。

形  {"v":1, "date":基準日, "from":さかのぼる最初の日, "src":出典,
     "items":{YJコード:[品名,メーカー]},
     "sc":[[YJコード,日付,前,後],…], "vc":[…同じ…]}
     sc 0=通常出荷 1=限定出荷 2=供給停止
     vc 0=出荷増 1=出荷通常 2=出荷減 3=出荷停止 4=薬価削除予定
変化の拾い方は build_html.py の ev / vev と同じ（連続する記録の前と後）。

終了コード  0 = 作った  1 = 異常（ファイルを作らない）
"""
import datetime
import json
import os
import sys
import unicodedata

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
DAYS = 60                 # ウィジェットは30日分まで使う。余裕を持たせて60日
MAX_BYTES = 450_000       # ウィジェットが1回に読める大きさ（512KB）より小さく保つ


def norm(v):
    return " ".join(unicodedata.normalize("NFKC", "" if v is None else str(v)).split())


def events(hist, lo):
    out = []
    for yj, pts in (hist or {}).items():
        for a, b in zip(pts, pts[1:]):
            if b[0] >= lo and a[1] != b[1]:
                out.append([yj, b[0], a[1], b[1]])
    out.sort(key=lambda x: (x[1], x[0]))
    return out


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "public", "widget-changes.json")
    snap = json.load(open(os.path.join(HERE, "snapshot.json"), encoding="utf-8"))
    date = snap["date"]
    names = {}
    wb = openpyxl.load_workbook(os.path.join(HERE, "latest.xlsx"), read_only=True, data_only=True)
    for r in wb.worksheets[0].iter_rows(min_row=3, values_only=True):
        if len(r) > 6 and r[4]:
            names[norm(r[4])] = [norm(r[5]), norm(r[6])]
    if len(names) < 10000:
        print(f"::warning::品目数が少なすぎます（{len(names)}）。様式が変わった可能性があります")
        return 1

    days = DAYS
    while True:
        lo = (datetime.date.fromisoformat(date) - datetime.timedelta(days=days - 1)).isoformat()
        sc = [e for e in events(snap.get("hist"), lo) if e[0] in names]
        vc = [e for e in events(snap.get("vhist"), lo) if e[0] in names]
        used = {e[0] for e in sc} | {e[0] for e in vc}
        body = json.dumps({
            "v": 1, "date": date, "from": lo,
            "src": "厚生労働省「医療用医薬品供給状況」を加工して作成",
            "items": {y: names[y] for y in sorted(used)}, "sc": sc, "vc": vc,
        }, ensure_ascii=False, separators=(",", ":"))
        if len(body.encode()) <= MAX_BYTES or days <= 30:
            break
        days -= 10
    if len(body.encode()) > 500_000:
        print("::warning::ウィジェット用データが大きすぎるため作りません")
        return 1
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    with open(out, "w", encoding="utf-8") as f:
        f.write(body)
    print(f"ウィジェット用データ：{date} 出荷対応{len(sc)}件・出荷量{len(vc)}件・{len(body.encode())//1024}KB（直近{days}日）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
