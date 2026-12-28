#!/usr/bin/env python3
"""
暫時性探測腳本：在可連線至 nsmo.vn 的環境（例如越南 self-hosted GitHub runner）
一次性抓取 NSMO 綜合儀表板全部 15 個端點的原始回應範例（外加少量歷史日期測試），
用於確認各端點的 JSON 欄位結構、HTML 表格格式與是否支援回溯歷史日期。

僅使用 Python 標準函式庫（>= 3.8），不會修改 docs/data/ 或 EXCEL_DIR。

使用方式：
    python scripts/probe_nsmo.py
    python scripts/probe_nsmo.py --out probe_samples --d1 2026-12-27 --d0 2026-12-28
"""
import argparse
import json
import os
import socket
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, datetime, timedelta, timezone

BASE = "https://www.nsmo.vn"
VN_TZ = timezone(timedelta(hours=7))
HEADERS = {
    "User-Agent": "Mozilla/5.0 (vietnam-power-load probe; +https://github.com/MrSuspence/vietnam-power-load)",
    "Accept": "application/json, text/html, text/plain, */*",
    "Referer": BASE + "/dashboard/tonghop",
    "X-Requested-With": "XMLHttpRequest",
}
socket.setdefaulttimeout(25)


def fmt_vn(d):
    return urllib.parse.quote(d.strftime("%d/%m/%Y"), safe="")


def fetch(url):
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=20) as r:
        body = r.read().decode("utf-8", errors="replace")
        return r.status, r.headers.get("Content-Type", ""), body


def summarize_json(body):
    obj = json.loads(body)
    if isinstance(obj, dict):
        info = {"type": "dict", "keys": list(obj.keys()), "__abp": obj.get("__abp")}
        inner = obj.get("result")
        if inner is None:
            inner = obj.get("data")
        if isinstance(inner, dict):
            info["inner_type"] = "dict"
            info["inner_keys"] = list(inner.keys())
            if isinstance(inner.get("data"), dict):
                info["inner_data_keys"] = list(inner["data"].keys())
            elif isinstance(inner.get("data"), list):
                info["inner_data_len"] = len(inner["data"])
        elif isinstance(inner, list):
            info["inner_type"] = "list"
            info["inner_len"] = len(inner)
            if inner and isinstance(inner[0], dict):
                info["first_item_keys"] = list(inner[0].keys())
        return info
    if isinstance(obj, list):
        return {
            "type": "list",
            "len": len(obj),
            "first_item_keys": list(obj[0].keys()) if obj and isinstance(obj[0], dict) else None,
        }
    return {"type": type(obj).__name__}


def main():
    today_vn = datetime.now(VN_TZ).date()
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="probe_samples")
    ap.add_argument("--d1", default=(today_vn - timedelta(days=1)).isoformat(),
                    help="BCSX/NLTT 報表日期（預設昨天 D-1，yyyy-mm-dd）")
    ap.add_argument("--d0", default=today_vn.isoformat(),
                    help="HTĐ/TTĐ 運轉日期（預設今天 D，yyyy-mm-dd）")
    ap.add_argument("--hist", default=(today_vn - timedelta(days=30)).isoformat(),
                    help="用來測試是否支援歷史查詢的較早日期（預設 30 天前，yyyy-mm-dd）")
    ap.add_argument("--sleep", type=float, default=0.5)
    args = ap.parse_args()

    d1 = date.fromisoformat(args.d1)
    d0 = date.fromisoformat(args.d0)
    dh = date.fromisoformat(args.hist)
    wk_start = d1 - timedelta(days=d1.weekday())
    wk_end = wk_start + timedelta(days=6)

    os.makedirs(args.out, exist_ok=True)

    targets = [
        # 1. BCSX (D-1)
        ("01_bcsx_phu_tai.json", f"/Dashboard/GetBcsxChartDataPhuTai?ngay={fmt_vn(d1)}"),
        ("02_bcsx_cong_suat_loai_hinh.json", f"/Dashboard/GetBcsxChartDataCongSuatTheoLoaiHinh?ngay={fmt_vn(d1)}"),
        ("03_bcsx_phan_bo_loai_hinh.json", f"/Dashboard/GetBcsxChartDataPhanBoTheoLoaiHinh?ngay={fmt_vn(d1)}"),
        ("04_bcsx_phan_bo_chu_so_huu.json", f"/Dashboard/GetBcsxChartDataPhanBoTheoChuSoHuu?ngay={fmt_vn(d1)}"),
        # 2. NLTT (D-1 & 該 ISO 週)
        ("05_nltt_tong_hop.json", f"/Dashboard/GetTongHopSanLuongNltt?ngay={fmt_vn(d1)}"),
        ("06_nltt_van_hanh_ngay.json", f"/Dashboard/GetSoLieuVanHanhNlttNgay?ngay={fmt_vn(d1)}"),
        ("07_nltt_van_hanh_tuan.json",
         f"/Dashboard/GetSoLieuVanHanhNlttTrongTuan?tungay={fmt_vn(wk_start)}&denngay={fmt_vn(wk_end)}"),
        ("08_nltt_cong_suat_mtmn.json",
         f"/Dashboard/GetSoLieuCongSuatMtmn?tungay={fmt_vn(wk_start)}&denngay={fmt_vn(wk_end)}"),
        ("09_nltt_phan_bo.json",
         f"/Dashboard/GetPhanBoNltt?tungay={fmt_vn(wk_start)}&denngay={fmt_vn(wk_end)}"),
        # 3. HTĐ (D)
        ("10_htd_nguon_dien.json", "/api/services/app/Pages/GetChartNguonDien"),
        ("11_htd_phu_tai.json", f"/api/services/app/Pages/GetChartPhuTaiVM?day={fmt_vn(d0)}"),
        ("12_htd_cong_suat_hd.html", f"/HTDCongSuatHD?day={fmt_vn(d0)}"),
        ("13_htd_thong_so_vh.html", f"/HTDThongSoVH?day={fmt_vn(d0)}"),
        # 4. TTĐ (D)
        ("14_ttd_gia_bien.json", f"/api/services/app/Pages/GetChartGiaBienVM?day={fmt_vn(d0)}"),
        ("15_ttd_cong_suat_hd.html", f"/TTDCongSuatHD?day={fmt_vn(d0)}"),
        # 5. 歷史日期回溯測試（預設 30 天前）
        ("hist_bcsx_phan_bo_loai_hinh.json", f"/Dashboard/GetBcsxChartDataPhanBoTheoLoaiHinh?ngay={fmt_vn(dh)}"),
        ("hist_nltt_van_hanh_ngay.json", f"/Dashboard/GetSoLieuVanHanhNlttNgay?ngay={fmt_vn(dh)}"),
        ("hist_htd_phu_tai.json", f"/api/services/app/Pages/GetChartPhuTaiVM?day={fmt_vn(dh)}"),
        ("hist_ttd_gia_bien.json", f"/api/services/app/Pages/GetChartGiaBienVM?day={fmt_vn(dh)}"),
        ("hist_ttd_cong_suat_hd.html", f"/TTDCongSuatHD?day={fmt_vn(dh)}"),
    ]

    summary = {
        "probed_at_vn": datetime.now(VN_TZ).isoformat(timespec="seconds"),
        "d1": d1.isoformat(),
        "d0": d0.isoformat(),
        "hist": dh.isoformat(),
        "week": [wk_start.isoformat(), wk_end.isoformat()],
        "results": [],
    }

    print(f"開始探測 {len(targets)} 個請求（d1={d1}, d0={d0}, hist={dh}, week={wk_start}..{wk_end}）", flush=True)
    for fname, path in targets:
        url = BASE + path
        rec = {"file": fname, "path": path}
        try:
            status, ctype, body = fetch(url)
            rec["status"] = status
            rec["content_type"] = ctype
            rec["bytes"] = len(body.encode("utf-8"))
            if fname.endswith(".json"):
                try:
                    rec["schema"] = summarize_json(body)
                except Exception as je:
                    rec["json_error"] = str(je)
            with open(os.path.join(args.out, fname), "w", encoding="utf-8") as f:
                f.write(body)
            print(f"  [OK] {fname} | HTTP {status} | {rec['bytes']} B | {rec.get('schema', ctype)}", flush=True)
        except urllib.error.HTTPError as e:
            rec["status"] = e.code
            rec["error"] = str(e)
            print(f"  [HTTP {e.code}] {fname}: {e}", flush=True)
        except Exception as e:
            rec["error"] = str(e)
            print(f"  [ERR] {fname}: {e}", flush=True)
        summary["results"].append(rec)
        time.sleep(args.sleep)

    with open(os.path.join(args.out, "_summary.json"), "w", encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)

    ok_cnt = sum(1 for r in summary["results"] if r.get("status") == 200)
    print(f"完成：{ok_cnt}/{len(targets)} 成功，結果已寫入 {args.out}/", flush=True)


if __name__ == "__main__":
    main()
