#!/usr/bin/env python3
"""
從 NSMO 抓取越南國家電力系統（HTĐ）運轉資料（30 分鐘區間），寫入 docs/data/：
  - phu_tai.csv      : 全國及北／中／南三區負載（MW），取自生產報告（BCSX）
                       quoc_gia_MW          = BCSX 的 "Quốc gia" 曲線（GetBcsxChartDataPhuTai）
  - co_cau_nguon.csv : 依電源類型區分的發電出力（MW），取自 BCSX
                       khac_chua_phan_loai  = NSMO 新增但尚未設置獨立欄位的電源類型加總

- 會針對每個檔案各自檢查並自動補齊從 START 到昨天（越南時間 UTC+7）缺少的所有日期。
- 會重新抓取最近 REFRESH_DAYS 天的資料，以防 NSMO 事後修正數據。
- 僅使用 Python 標準函式庫（>= 3.8）。

使用方式：
    python scripts/fetch_nsmo.py                 # 補齊缺少的日期至昨天
    python scripts/fetch_nsmo.py --from 2025-01-01
    python scripts/fetch_nsmo.py --refresh 0     # 不重新抓取已存在的日期

資料來源：https://www.nsmo.vn/dashboard/tonghop（網站內部端點，非公開 API）。
"""
import argparse
import csv
import json
import os
import socket
import sys
import time
import unicodedata
import urllib.parse
import urllib.request
from datetime import date, datetime, timedelta, timezone

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "docs", "data")
PT_PATH = os.path.join(DATA, "phu_tai.csv")
CC_PATH = os.path.join(DATA, "co_cau_nguon.csv")
META_PATH = os.path.join(DATA, "meta.json")

BASE = "https://www.nsmo.vn"
URL_MIEN = BASE + "/Dashboard/GetBcsxChartDataPhuTai?ngay={d}"
URL_NGUON = BASE + "/Dashboard/GetBcsxChartDataCongSuatTheoLoaiHinh?ngay={d}"

PT_COLS = ["ngay", "gio", "quoc_gia_MW", "bac_MW", "trung_MW", "nam_MW"]


def norm(s):
    """將曲線名稱正規化（NFC、小寫），避免因越南文音調編碼方式不同而比對失敗。"""
    return unicodedata.normalize("NFC", str(s or "")).strip().lower()


# BCSX 負載曲線名稱（須保留越南文以比對 API）-> CSV 欄位名稱（MW）
MIEN = {norm("Quốc gia"): "quoc_gia_MW", norm("Bắc"): "bac_MW",
        norm("Trung"): "trung_MW", norm("Nam"): "nam_MW"}

# NSMO 電源類型名稱（須保留越南文以比對 API）-> CSV 欄位名稱（MW）
NGUON = {
    "Nhiệt điện than": "nd_than",
    "Tuabin khí (GAS)": "tbk_khi",
    "Tuabin khí (DO)": "tbk_dau",
    "Nhiệt điện dầu FO": "nd_dau_fo",
    "Nhiệt điện dầu DO": "nd_dau_do",
    "Thủy điện": "thuy_dien",
    "Mua TQ": "nhap_khau_tq",
    "Sinh khối": "sinh_khoi",
    "Gió": "dien_gio",
    "Mặt trời farm": "mt_farm",
    "ĐMTMN (ĐC)": "mt_mai_nha",
    "Nhiệt điện khác": "nd_khac",
}
CC_KHAC = "khac_chua_phan_loai"
CC_COLS = ["ngay", "gio"] + list(NGUON.values()) + [CC_KHAC]

VN_TZ = timezone(timedelta(hours=7))
HEADERS = {
    "User-Agent": "Mozilla/5.0 (phu-tai-htd dashboard; +https://github.com)",
    "Accept": "application/json, text/plain, */*",
    "Referer": BASE + "/dashboard/tonghop",
}
WARNED = set()
socket.setdefaulttimeout(25)


def get_json(url, retries=6):
    last = None
    transient_tokens = ("407", "Tunnel", "Proxy", "429", "502", "503", "504", "timed out")
    for i in range(retries):
        try:
            req = urllib.request.Request(url, headers=HEADERS)
            with urllib.request.urlopen(req, timeout=20) as r:
                return json.loads(r.read().decode("utf-8"))
        except Exception as e:  # 網路不穩、proxy 407、5xx 等錯誤
            last = e
            if i < retries - 1:
                msg = str(e)
                if any(tok in msg for tok in transient_tokens):
                    wait = min(30, 5 * (2 ** i))
                    print(f"  [重試 {i + 1}/{retries - 1}] {url} 暫時性錯誤，{wait} 秒後重試：{msg}", flush=True)
                else:
                    wait = 2 * (i + 1)
                time.sleep(wait)
    raise RuntimeError(f"{url}: {last}")


def hlab(hh):
    return "24:00" if hh == "00:00" else hh


def hour_order(hh):
    return (hh == "00:00", hh)


def fetch_phu_tai(d, ds):
    """取得日期 d 的 48 筆負載資料；若 NSMO 尚未提供完整資料則回傳 None。

    全國與分區負載統一取自 BCSX，以與 NSMO 公布數值一致並能與發電結構平衡。
    """
    bcsx = get_json(URL_MIEN.format(d=ds)).get("result") or []
    reg = {}
    for s in bcsx:
        col = MIEN.get(norm(s.get("name")))
        if not col:
            continue
        for p in s.get("data") or []:
            v = p.get("value")
            if v is not None:
                reg.setdefault(p.get("hour"), {})[col] = round(float(v), 1)
    if len(reg) < 48:
        return None

    rows = []
    for hh in sorted(reg, key=hour_order):
        r = reg[hh]
        if any(c not in r for c in ("bac_MW", "trung_MW", "nam_MW")):
            return None
        qg_v = r.get("quoc_gia_MW")
        if qg_v is None:  # 備援：NSMO 未回傳「Quốc gia（全國）」曲線時改以三區加總
            qg_v = round(r["bac_MW"] + r["trung_MW"] + r["nam_MW"], 1)
            if "qg" not in WARNED:
                WARNED.add("qg")
                print("  警告：BCSX 缺少 'Quốc gia'（全國）曲線，暫以北 + 中 + 南加總替代", flush=True)
        rows.append({"ngay": d.isoformat(), "gio": hlab(hh), "quoc_gia_MW": qg_v,
                     "bac_MW": r["bac_MW"], "trung_MW": r["trung_MW"], "nam_MW": r["nam_MW"]})
    if any(float(r["quoc_gia_MW"] or 0) <= 0 for r in rows):
        return None
    return rows


def fetch_co_cau(d, ds):
    """取得日期 d 的 48 筆發電結構資料；若尚未有資料則回傳 None。"""
    res = get_json(URL_NGUON.format(d=ds)).get("result") or []
    by_hour = {}
    for s in res:
        name = s.get("name")
        col = NGUON.get(name)
        if not col:
            # 不略過未知類型：累加至「其他（未分類）」欄位以維持總發電量完整。
            if name not in WARNED:
                WARNED.add(name)
                print(f"  警告：發現尚未建欄的新電源類型：{name!r}（已寫入 {CC_KHAC}）", flush=True)
            for p in s.get("data") or []:
                v = p.get("value")
                h = by_hour.setdefault(p.get("hour"), {})
                h[CC_KHAC] = round(float(h.get(CC_KHAC) or 0) + float(v or 0), 1)
            continue
        for p in s.get("data") or []:
            v = p.get("value")
            by_hour.setdefault(p.get("hour"), {})[col] = "" if v is None else round(float(v), 1)
    if len(by_hour) < 48:
        return None
    hours = sorted(by_hour, key=hour_order)
    rows, tot = [], 0.0
    for hh in hours:
        r = {"ngay": d.isoformat(), "gio": hlab(hh)}
        for col in CC_COLS[2:]:
            v = by_hour[hh].get(col, "" if col != CC_KHAC else 0.0)
            r[col] = v
            tot += float(v or 0)
        rows.append(r)
    return rows if tot > 0 else None


def load(path):
    out = {}
    if os.path.exists(path):
        with open(path, newline="", encoding="utf-8") as f:
            for r in csv.DictReader(f):
                out.setdefault(r["ngay"], []).append(r)
    return out


def stale_days(data, col):
    """找出以舊結構抓取的日期 -> 需重新抓取。在重抓完成前仍保留舊資料。

    判斷方式：檔案內含欄位 col，但該日期的 col 值為空白。
    """
    return {k for k, rows in data.items() if any(col in r and (r[col] or "") == "" for r in rows)}


def pending_from_meta():
    """從 meta.json 讀取上次尚未完成重抓的日期清單。"""
    try:
        with open(META_PATH, encoding="utf-8") as f:
            return json.load(f).get("can_lay_lai") or {}
    except Exception:
        return {}


def save(path, cols, by_day):
    tmp = path + ".tmp"
    with open(tmp, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=cols, lineterminator="\n")
        w.writeheader()
        for k in sorted(by_day):
            for r in by_day[k]:
                w.writerow({c: r.get(c, "") for c in cols})
    os.replace(tmp, path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--from", dest="start", default=os.environ.get("NSMO_START", "2026-01-01"))
    ap.add_argument("--refresh", type=int, default=int(os.environ.get("REFRESH_DAYS", "2")))
    ap.add_argument("--max-days", type=int, default=500)
    ap.add_argument("--sleep", type=float, default=0.4)
    ap.add_argument("--budget-min", type=float, default=float(os.environ.get("BUDGET_MIN", "40")),
                    help="超過此執行時間上限（分鐘）即停止並儲存已抓取進度；下次執行時繼續。")
    a = ap.parse_args()

    sets = {}
    pending = pending_from_meta()
    # pt：若已移除的舊欄位 quoc_gia_trangchu_MW 為空，代表該日期仍取自首頁舊圖表而非 BCSX。
    for n, path, cols, fn, mark in (("pt", PT_PATH, PT_COLS, fetch_phu_tai, "quoc_gia_trangchu_MW"),
                                    ("cc", CC_PATH, CC_COLS, fetch_co_cau, CC_KHAC)):
        data = load(path)
        redo = (stale_days(data, mark) | set(pending.get(n) or [])) & set(data)
        sets[n] = {"path": path, "cols": cols, "fn": fn, "data": data, "redo": redo}
        if sets[n]["redo"]:
            print(f"  {os.path.basename(path)}：共有 {len(sets[n]['redo'])} 天為舊資料結構，將重新抓取。", flush=True)

    yesterday = datetime.now(VN_TZ).date() - timedelta(days=1)
    plan, d = [], date.fromisoformat(a.start)
    while d <= yesterday:
        k = d.isoformat()
        need = [n for n, s in sets.items()
                if k not in s["data"] or k in s["redo"] or len(s["data"][k]) < 48
                or (yesterday - d).days < a.refresh]
        if need:
            plan.append((d, need))
        d += timedelta(days=1)
    plan = plan[-a.max_days:]
    # 優先抓取最近的日期（昨天與需刷新日），再補抓較早的歷史資料。
    recent = [p for p in plan if (yesterday - p[0]).days <= max(a.refresh, 1)]
    plan = recent + [p for p in plan if p not in recent]
    print(f"需抓取 {len(plan)} 天（截至 {yesterday.isoformat()}）。", flush=True)

    def save_all():
        os.makedirs(DATA, exist_ok=True)
        meta = {"nguon": BASE + "/dashboard/tonghop",
                "cap_nhat_luc": datetime.now(VN_TZ).isoformat(timespec="minutes")}
        for n, s in sets.items():
            save(s["path"], s["cols"], s["data"])
            days = sorted(s["data"])
            meta[os.path.basename(s["path"])] = {
                "so_ngay": len(days),
                "ngay_dau": days[0] if days else None,
                "ngay_cuoi": days[-1] if days else None,
            }
        meta["ngay_cuoi"] = meta["phu_tai.csv"]["ngay_cuoi"]
        # 保留尚未重抓完成的日期清單供下次續跑（因舊標記欄位在存檔時已移除）。
        meta["can_lay_lai"] = {n: sorted(s["redo"]) for n, s in sets.items() if s["redo"]}
        with open(META_PATH, "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False, indent=1)

    t0 = time.time()
    ok = {n: 0 for n in sets}
    miss = {n: [] for n in sets}
    err, streak = [], 0
    for i, (d, need) in enumerate(plan, 1):
        if time.time() - t0 > a.budget_min * 60:
            print(f"已達 {a.budget_min:.0f} 分鐘時間上限：停在 {d.isoformat()}，已儲存進度；下次執行將接續處理。", flush=True)
            break
        ds = urllib.parse.quote(d.strftime("%d/%m/%Y"), safe="")
        td = time.time()
        failed = False
        for n in need:
            try:
                rows = sets[n]["fn"](d, ds)
            except Exception as e:
                err.append(f"{d} {n}: {e}")
                print("  錯誤", d, n, e, flush=True)
                failed = True
                continue
            if rows is None:
                miss[n].append(d.isoformat())
            else:
                sets[n]["data"][d.isoformat()] = rows
                sets[n]["redo"].discard(d.isoformat())
                ok[n] += 1
        streak = streak + 1 if failed else 0
        if streak >= 3:
            print("停止：連續 3 天呼叫 NSMO 失敗（可能斷線或遭封鎖）。", flush=True)
            break
        if time.time() - td > 15:
            print(f"  較慢：{d.isoformat()} 耗時 {time.time() - td:.0f} 秒", flush=True)
        if i % 20 == 0 or i == len(plan):
            print(f"  進度 {i}/{len(plan)} 天，目前 {d.isoformat()}（已耗時 {(time.time() - t0) / 60:.1f} 分鐘）", flush=True)
        if i % 10 == 0:
            save_all()
        time.sleep(a.sleep)

    save_all()

    print(f"負載：成功 {ok['pt']} 天；發電結構：成功 {ok['cc']} 天；錯誤數：{len(err)}。")
    for n, lab in (("pt", "負載"), ("cc", "發電結構")):
        if miss[n]:
            print(f"  NSMO 尚未提供完整{lab}資料的日期：", ", ".join(miss[n][:20]))
    # 當所有請求皆失敗時回傳非零結束碼（讓 GitHub 寄送通知信）：通常為斷線或遭封鎖。
    if err and sum(ok.values()) == 0:
        sys.exit(1)


if __name__ == "__main__":
    main()
