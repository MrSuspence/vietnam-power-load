#!/usr/bin/env python3
"""
從 NSMO 綜合儀表板抓取其餘 13 個端點（NLTT 再生能源、HTĐ 電力系統、TTĐ 電力市場、
以及 BCSX 分布統計），寫入 docs/data/：

歷史累積 CSV：
  - nltt_daily.csv       : 每日再生能源發電量（GWh）、P max（MW）、商轉裝置容量 P COD（MW）
  - mtmn_30m.csv         : 五大配電公司屋頂型光電 30 分鐘出力（MW）
  - htd_forecast_30m.csv : HTĐ 預測負載 30 分鐘曲線（MW）
  - ttd_price_30m.csv    : TTĐ 系統與分區邊際電價 30 分鐘曲線（đ/kWh）
  - capacity_daily.csv   : 每日總裝置容量與午間低谷／晚間尖峰預計調度出力（MW，取自 TTDCongSuatHD）

最新快照 JSON（覆寫更新，避免 repo 歷史膨脹）：
  - latest_snapshot.json : BCSX 電源與業主占比（API 實際單位為日 MWh）、NLTT 電廠座數、
                           HTĐ 電源結構快照、HTD/TTD 調度表與運轉參數摘要
  - meta_extra.json      : 擴充資料集更新時間與起迄日期

僅使用 Python 標準函式庫（>= 3.8）。
"""
import argparse
import csv
import html
import json
import os
import re
import socket
import sys
import time
import unicodedata
import urllib.parse
import urllib.request
from datetime import date, datetime, timedelta, timezone
from html.parser import HTMLParser

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "docs", "data")

NLTT_PATH = os.path.join(DATA, "nltt_daily.csv")
MTMN_PATH = os.path.join(DATA, "mtmn_30m.csv")
FC_PATH = os.path.join(DATA, "htd_forecast_30m.csv")
PRICE_PATH = os.path.join(DATA, "ttd_price_30m.csv")
CAP_PATH = os.path.join(DATA, "capacity_daily.csv")
SNAP_PATH = os.path.join(DATA, "latest_snapshot.json")
META_EXTRA_PATH = os.path.join(DATA, "meta_extra.json")

BASE = "https://www.nsmo.vn"
VN_TZ = timezone(timedelta(hours=7))
HEADERS = {
    "User-Agent": "Mozilla/5.0 (vietnam-power-load dashboard; +https://github.com/MrSuspence/vietnam-power-load)",
    "Accept": "application/json, text/html, text/plain, */*",
    "Referer": BASE + "/dashboard/tonghop",
    "X-Requested-With": "XMLHttpRequest",
}
socket.setdefaulttimeout(25)

NLTT_COLS = [
    "ngay",
    "solar_gwh", "wind_gwh", "rooftop_comm_gwh", "rooftop_gen_gwh", "biomass_gwh",
    "solar_max_MW", "solar_cod_MW", "wind_max_MW", "wind_cod_MW",
    "biomass_max_MW", "biomass_cod_MW", "total_max_MW", "total_cod_MW",
    "total_gen_mwh", "nltt_all_pmax_MW",
]
MTMN_UTILS = ["EVNHCMC", "EVNHANOI", "EVNCPC", "EVNSPC", "EVNNPC"]
MTMN_COLS = ["ngay", "gio"] + MTMN_UTILS
FC_COLS = ["ngay", "gio", "ht_MW", "mb_MW", "mt_MW", "mn_MW"]
PRICE_COLS = ["ngay", "gio", "ht_vnd_kwh", "mb_vnd_kwh", "mt_vnd_kwh", "mn_vnd_kwh"]
CAP_COLS = ["ngay", "loai", "installed_MW", "midday_MW", "evening_MW"]


def norm(s):
    return unicodedata.normalize("NFC", str(s or "")).strip().lower()


# 越南文項目名稱 -> 穩定鍵值與繁中顯示名稱
CAP_MAP = {
    norm("Toàn quốc"): ("total", "全國合計"),
    norm("Thủy điện"): ("hydro", "水力發電"),
    norm("Nhiệt điện than"): ("coal", "燃煤發電"),
    norm("Nhiệt điện khí"): ("gas", "燃氣發電"),
    norm("Nhiệt điện dầu"): ("oil", "燃油發電"),
    norm("Sinh khối"): ("biomass", "生質能"),
    norm("Điện mặt trời trang trại (*)"): ("solar_farm", "地面型光電"),
    norm("Điện mặt trời trang trại"): ("solar_farm", "地面型光電"),
    norm("Điện gió (*)"): ("wind", "風力發電"),
    norm("Điện gió"): ("wind", "風力發電"),
    norm("Điện mặt trời mái nhà (**)"): ("solar_rooftop", "屋頂型光電"),
    norm("Điện mặt trời mái nhà"): ("solar_rooftop", "屋頂型光電"),
    norm("Loại khác"): ("other", "其他"),
}

HTD_HD_MAP = {
    norm("Quốc gia + ĐMT mái nhà (ước tính thương phẩm)"): ("total_comm", "全國＋屋頂光電（商轉推估）"),
    norm("Quốc gia + ĐMT mái nhà (ước tính đầu cực)"): ("total_gen", "全國＋屋頂光電（發電端推估）"),
    norm("Thủy điện"): ("hydro", "水力發電"),
    norm("Nhiệt điện than"): ("coal", "燃煤發電"),
    norm("Tuabin khí (Gas + Dầu DO)"): ("gas_do", "燃氣渦輪（天然氣＋柴油）"),
    norm("Nhiệt điện dầu"): ("oil", "燃油發電"),
    norm("Điện gió"): ("wind", "風力發電"),
    norm("ĐMT trang trại"): ("solar_farm", "地面型光電"),
    norm("ĐMT mái nhà (ước tính thương phẩm)"): ("rooftop_comm", "屋頂型光電（商轉推估）"),
    norm("ĐMT mái nhà (ước tính đầu cực)"): ("rooftop_gen", "屋頂型光電（發電端推估）"),
    norm("Nhập khẩu điện"): ("import", "進口電力"),
    norm("Khác (Sinh khối, Diesel Nam, …)"): ("other", "其他（生質能、南部柴油等）"),
    norm("Khác (Sinh khối, Diesel Nam, ...)"): ("other", "其他（生質能、南部柴油等）"),
}

TYPE_LABEL_ZH = {
    norm("Thủy điện"): ("hydro", "水力發電"),
    norm("NĐ Than"): ("coal", "燃煤發電"),
    norm("Nhiệt điện than"): ("coal", "燃煤發電"),
    norm("NĐ Dầu (DO)"): ("oil_do", "柴油發電（DO）"),
    norm("NĐ Dầu (FO)"): ("oil_fo", "重油發電（FO）"),
    norm("Nhiệt điện chạy dầu"): ("oil", "燃油發電"),
    norm("TBK"): ("gas", "燃氣渦輪"),
    norm("TBK chạy dầu"): ("gas_oil", "燃氣渦輪（燒油）"),
    norm("Nhiệt điện tuabin khí hỗn hợp"): ("ccgt", "複循環燃氣發電"),
    norm("Nhiệt điện chạy khí"): ("gas_single", "單循環燃氣發電"),
    norm("Nhiệt điện khác"): ("thermal_other", "其他火力發電"),
    norm("Mặt trời"): ("solar", "太陽光電"),
    norm("Điện mặt trời"): ("solar", "太陽光電"),
    norm("NMĐ mặt trời"): ("solar", "太陽光電廠"),
    norm("Gió"): ("wind", "風力發電"),
    norm("Điện gió"): ("wind", "風力發電"),
    norm("NMĐ gió"): ("wind", "風力發電廠"),
    norm("Sinh khối"): ("biomass", "生質能"),
    norm("Điện sinh khối"): ("biomass", "生質能發電"),
    norm("NMĐ sinh khối"): ("biomass", "生質能電廠"),
    norm("MTMN"): ("rooftop", "屋頂型光電"),
    norm("Nhập khẩu"): ("import", "進口電力"),
    norm("Khác"): ("other", "其他"),
}

OWNER_LABEL_ZH = {
    norm("EVN"): ("evn", "EVN（越南電力集團）"),
    norm("EVNGENCO 1"): ("evngenco1", "EVNGENCO 1"),
    norm("EVNGENCO 2"): ("evngenco2", "EVNGENCO 2"),
    norm("EVNGENCO 3"): ("evngenco3", "EVNGENCO 3"),
    norm("PVN"): ("pvn", "PVN（越南油氣）"),
    norm("TKV"): ("tkv", "TKV（煤炭礦產）"),
    norm("BOT"): ("bot", "BOT（民營電廠）"),
    norm("JSC"): ("jsc", "JSC（股份公司）"),
    norm("Nhập khẩu"): ("import", "進口電力"),
    norm("Khác"): ("other", "其他"),
}


def map_label(mapping, raw, fallback_prefix="other"):
    k = norm(raw)
    if k in mapping:
        return mapping[k]
    return (f"{fallback_prefix}", str(raw or "").strip())


def parse_vn_num(s):
    """解析越南數字字串（例如 '99368,5'、'-124,6'、'1.234,5'）。"""
    t = str(s or "").strip().replace("\xa0", "").replace(" ", "")
    if not t:
        return None
    if "," in t and "." in t:
        if t.rfind(",") > t.rfind("."):
            t = t.replace(".", "").replace(",", ".")
        else:
            t = t.replace(",", "")
    elif "," in t:
        t = t.replace(",", ".")
    try:
        return round(float(t), 3)
    except ValueError:
        return None


def parse_iso_slot(ts):
    """將 '2026-12-28T00:00:00' 對應至前一天的 '24:00'；其他時刻回傳當日 'HH:MM'。"""
    s = str(ts or "").strip().replace(" ", "T")
    if len(s) < 16:
        return None, None
    d_str, hh = s[:10], s[11:16]
    if hh == "00:00":
        prev = date.fromisoformat(d_str) - timedelta(days=1)
        return prev.isoformat(), "24:00"
    return d_str, hh


def parse_title_date(text):
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", text or "")
    if not m:
        return None
    dd, mm, yyyy = int(m.group(1)), int(m.group(2)), int(m.group(3))
    return date(yyyy, mm, dd).isoformat()


def hour_key(gio):
    return (gio == "24:00", gio)


class SimpleTableParser(HTMLParser):
    """擷取 HTML 片段中的標題文字（.chart-title）與表格列（tr/th/td）。"""

    def __init__(self):
        super().__init__()
        self.in_title = False
        self.in_cell = False
        self.in_row = False
        self.title_parts = []
        self.rows = []
        self._cur_row = []
        self._cur_cell = []
        self._div_depth = 0
        self._title_depth = None

    def handle_starttag(self, tag, attrs):
        attr = dict(attrs)
        cls = attr.get("class", "")
        if tag == "div":
            self._div_depth += 1
            if "chart-title" in cls.split():
                self.in_title = True
                self._title_depth = self._div_depth
        elif tag == "tr":
            self.in_row = True
            self._cur_row = []
        elif tag in ("td", "th") and self.in_row:
            self.in_cell = True
            self._cur_cell = []

    def handle_endtag(self, tag):
        if tag == "div":
            if self.in_title and self._div_depth == self._title_depth:
                self.in_title = False
                self._title_depth = None
            self._div_depth = max(0, self._div_depth - 1)
        elif tag in ("td", "th") and self.in_cell:
            self.in_cell = False
            txt = re.sub(r"\s+", " ", html.unescape("".join(self._cur_cell))).strip()
            self._cur_row.append(txt)
        elif tag == "tr" and self.in_row:
            self.in_row = False
            if self._cur_row:
                self.rows.append(self._cur_row)

    def handle_data(self, data):
        if self.in_title:
            self.title_parts.append(data)
        if self.in_cell:
            self._cur_cell.append(data)

    @property
    def title(self):
        return re.sub(r"\s+", " ", html.unescape("".join(self.title_parts))).strip()


def parse_ttd_cong_suat_html(body):
    """解析 /TTDCongSuatHD 回傳的 HTML（含總裝置容量與午間低谷／晚間尖峰預計調度）。"""
    p = SimpleTableParser()
    p.feed(body)
    d_iso = parse_title_date(p.title)
    rows = []
    for r in p.rows[1:]:  # 略過表頭
        if len(r) < 4:
            continue
        key, label = map_label(CAP_MAP, r[0], fallback_prefix="other")
        inst = parse_vn_num(r[1])
        mid = parse_vn_num(r[2])
        eve = parse_vn_num(r[3])
        if inst is None and mid is None and eve is None:
            continue
        rows.append({
            "key": key,
            "label": label,
            "installed_mw": inst,
            "midday_mw": mid,
            "evening_mw": eve,
        })
    return {"date": d_iso, "rows": rows}


def parse_htd_cong_suat_html(body):
    """解析 /HTDCongSuatHD 回傳的 HTML（實際午間低谷／晚間尖峰調度出力，通常為 D-1）。"""
    p = SimpleTableParser()
    p.feed(body)
    d_iso = parse_title_date(p.title)
    rows = []
    for r in p.rows[1:]:
        if len(r) < 3:
            continue
        key, label = map_label(HTD_HD_MAP, r[0], fallback_prefix="other")
        rows.append({
            "key": key,
            "label": label,
            "midday_mw": parse_vn_num(r[1]),
            "evening_mw": parse_vn_num(r[2]),
        })
    return {"date": d_iso, "rows": rows}


def parse_htd_thong_so_html(body):
    """解析 /HTDThongSoVH 回傳的 HTML（最高出力、總發電與進口量、各電源日發電量 tr.kWh = GWh）。"""
    text = html.unescape(re.sub(r"<br\s*/?>", "\n", body, flags=re.I))
    text = html.unescape(re.sub(r"<[^>]+>", " ", text))
    text = re.sub(r"[ \t\r]+", " ", text)
    d_iso = parse_title_date(text)

    def extract_block(keyword):
        idx = text.find(keyword)
        if idx < 0:
            return None
        seg = text[idx:idx + 300]
        mp = re.search(r"lớn nhất trong ngày:\s*([\d.,]+)\s*MW(?:\s*\(Lúc\s*([0-9:]+)\))?", seg, re.I)
        me = re.search(r"sản xuất và nhập khẩu:\s*([\d.,]+)\s*triệu\s*kWh", seg, re.I)
        return {
            "pmax_mw": parse_vn_num(mp.group(1)) if mp else None,
            "pmax_time": mp.group(2) if mp and mp.group(2) else None,
            "energy_gwh": parse_vn_num(me.group(1)) if me else None,
        }

    comm = extract_block("ước tính thương phẩm")
    gen = extract_block("ước tính đầu cực")

    breakdown = []
    b_idx = text.find("Cơ cấu sản lượng huy động nguồn điện trong ngày:")
    if b_idx >= 0:
        tail = text[b_idx + len("Cơ cấu sản lượng huy động nguồn điện trong ngày:"):]
        for m in re.finditer(r"-\s*([^\n]+?)\s+(-?[\d.,]+)\s+triệu\s*kWh", tail):
            raw_name = m.group(1).strip()
            val = parse_vn_num(m.group(2))
            key, label = map_label(HTD_HD_MAP, raw_name, fallback_prefix="other")
            breakdown.append({"key": key, "label": label, "energy_gwh": val})

    return {
        "date": d_iso,
        "commercial": comm,
        "generator": gen,
        "breakdown": breakdown,
    }


def http_get(path, retries=4):
    url = BASE + path
    last = None
    transient_tokens = ("407", "Tunnel", "Proxy", "429", "502", "503", "504", "timed out")
    for i in range(retries):
        try:
            req = urllib.request.Request(url, headers=HEADERS)
            with urllib.request.urlopen(req, timeout=20) as r:
                return r.read().decode("utf-8", errors="replace")
        except Exception as e:
            last = e
            if i < retries - 1:
                msg = str(e)
                if any(tok in msg for tok in transient_tokens):
                    wait = min(30, 5 * (2 ** i))
                    print(f"  [重試 {i + 1}/{retries - 1}] {path} 暫時性錯誤，{wait} 秒後重試：{msg}", flush=True)
                else:
                    wait = 2 * (i + 1)
                time.sleep(wait)
    raise RuntimeError(f"{url}: {last}")


def get_json(path):
    return json.loads(http_get(path))


def fmt_vn(d):
    return urllib.parse.quote(d.strftime("%d/%m/%Y"), safe="")


def load_by_day(path):
    out = {}
    if os.path.exists(path):
        with open(path, newline="", encoding="utf-8") as f:
            for r in csv.DictReader(f):
                out.setdefault(r["ngay"], []).append(r)
    return out


def save_by_day(path, cols, by_day, sort_key=None):
    os.makedirs(DATA, exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=cols, lineterminator="\n")
        w.writeheader()
        for k in sorted(by_day):
            rows = by_day[k]
            if sort_key:
                rows = sorted(rows, key=sort_key)
            for r in rows:
                w.writerow({c: "" if r.get(c) is None else r.get(c, "") for c in cols})
    os.replace(tmp, path)


def rnum(v, nd=3):
    if v is None or v == "":
        return ""
    try:
        return round(float(v), nd)
    except (TypeError, ValueError):
        return ""


def fetch_nltt_day(d):
    """結合 GetTongHopSanLuongNltt 與 GetSoLieuVanHanhNlttNgay。"""
    ds = fmt_vn(d)
    r_sum = ((get_json(f"/Dashboard/GetTongHopSanLuongNltt?ngay={ds}").get("result") or {}).get("data")) or {}
    r_ops = ((get_json(f"/Dashboard/GetSoLieuVanHanhNlttNgay?ngay={ds}").get("result") or {}).get("data")) or {}
    if not r_sum and not r_ops:
        return None
    if r_ops.get("totalEnergy") in (None, 0) and r_sum.get("solarEnergy") in (None, 0) and r_sum.get("windEnergy") in (None, 0):
        return None
    return {
        "ngay": d.isoformat(),
        "solar_gwh": rnum(r_sum.get("solarEnergy"), 3),
        "wind_gwh": rnum(r_sum.get("windEnergy"), 3),
        "rooftop_comm_gwh": rnum(r_sum.get("rooftopSolarEnergy"), 3),
        "rooftop_gen_gwh": "",
        "biomass_gwh": rnum(r_sum.get("biomassEnergy"), 3),
        "solar_max_MW": rnum(r_ops.get("solarMax"), 1),
        "solar_cod_MW": rnum(r_ops.get("solarCOD"), 1),
        "wind_max_MW": rnum(r_ops.get("windMax"), 1),
        "wind_cod_MW": rnum(r_ops.get("windCOD"), 1),
        "biomass_max_MW": rnum(r_ops.get("biomassMax"), 1),
        "biomass_cod_MW": rnum(r_ops.get("biomassCOD"), 1),
        "total_max_MW": rnum(r_ops.get("totalMax"), 1),
        "total_cod_MW": rnum(r_ops.get("totalCOD"), 1),
        "total_gen_mwh": rnum(r_ops.get("totalEnergy"), 1),
        "nltt_all_pmax_MW": "",
    }


def apply_nltt_week(wk_start, wk_end, nltt_by_day):
    """用 GetSoLieuVanHanhNlttTrongTuan 補上屋頂光電發電端 GWh 與含屋頂 P max（MW）。"""
    res = (get_json(f"/Dashboard/GetSoLieuVanHanhNlttTrongTuan?tungay={fmt_vn(wk_start)}&denngay={fmt_vn(wk_end)}").get("result")) or {}
    # 建立 "dd-mm" -> iso date 對照表
    dmap = {}
    cur = wk_start
    while cur <= wk_end:
        dmap[cur.strftime("%d-%m")] = cur.isoformat()
        cur += timedelta(days=1)

    rooftop_by_day = {}
    for col in res.get("columns") or []:
        if "mtmn" in norm(col.get("name")):
            for p in col.get("data") or []:
                iso = dmap.get(str(p.get("day", "")).strip())
                if iso and p.get("value") is not None:
                    rooftop_by_day[iso] = round(float(p["value"]) / 1000.0, 3)

    pmax_by_day = {}
    for p in res.get("line") or []:
        iso = dmap.get(str(p.get("day", "")).strip())
        if iso and p.get("value") is not None:
            pmax_by_day[iso] = round(float(p["value"]), 1)

    for iso in set(rooftop_by_day) | set(pmax_by_day):
        if iso in nltt_by_day and nltt_by_day[iso]:
            row = nltt_by_day[iso][0]
            if iso in rooftop_by_day:
                row["rooftop_gen_gwh"] = rooftop_by_day[iso]
            if iso in pmax_by_day:
                row["nltt_all_pmax_MW"] = pmax_by_day[iso]


def fetch_mtmn_week(wk_start, wk_end):
    """回傳 dict: {ngay_iso: [rows...]}。"""
    res = ((get_json(f"/Dashboard/GetSoLieuCongSuatMtmn?tungay={fmt_vn(wk_start)}&denngay={fmt_vn(wk_end)}").get("result") or {}).get("data")) or []
    by_slot = {}
    for s in res:
        name = str(s.get("name") or s.get("Name") or "").strip().upper()
        if name not in MTMN_UTILS:
            continue
        for p in s.get("data") or s.get("Data") or []:
            d_iso, hh = parse_iso_slot(p.get("time") or p.get("Time"))
            if not d_iso:
                continue
            v = p.get("value") if p.get("value") is not None else p.get("Value")
            by_slot.setdefault((d_iso, hh), {})[name] = "" if v is None else round(float(v), 2)
    out = {}
    for (d_iso, hh), vals in by_slot.items():
        row = {"ngay": d_iso, "gio": hh}
        for u in MTMN_UTILS:
            row[u] = vals.get(u, "")
        out.setdefault(d_iso, []).append(row)
    return out


def fetch_htd_forecast(d):
    res = (((get_json(f"/api/services/app/Pages/GetChartPhuTaiVM?day={fmt_vn(d)}").get("result") or {}).get("data")) or {}).get("phuTais") or []
    rows = []
    for p in res:
        d_iso, hh = parse_iso_slot(p.get("thoiGian"))
        if not d_iso:
            continue
        if d_iso != d.isoformat():
            continue
        rows.append({
            "ngay": d_iso,
            "gio": hh,
            "ht_MW": rnum(p.get("congSuatHT"), 1),
            "mb_MW": rnum(p.get("congSuatMB"), 1),
            "mt_MW": rnum(p.get("congSuatMT"), 1),
            "mn_MW": rnum(p.get("congSuatMN"), 1),
        })
    return rows or None


def fetch_ttd_price(d):
    res = (((get_json(f"/api/services/app/Pages/GetChartGiaBienVM?day={fmt_vn(d)}").get("result") or {}).get("data")) or {}).get("giaBiens") or []
    rows = []
    for p in res:
        d_iso, hh = parse_iso_slot(p.get("thoiGian"))
        if not d_iso:
            continue
        if d_iso != d.isoformat():
            continue
        rows.append({
            "ngay": d_iso,
            "gio": hh,
            "ht_vnd_kwh": rnum(p.get("giaBienHT"), 2),
            "mb_vnd_kwh": rnum(p.get("giaBienMB"), 2),
            "mt_vnd_kwh": rnum(p.get("giaBienMT"), 2),
            "mn_vnd_kwh": rnum(p.get("giaBienMN"), 2),
        })
    return rows or None


def fetch_capacity_day(d):
    parsed = parse_ttd_cong_suat_html(http_get(f"/TTDCongSuatHD?day={fmt_vn(d)}"))
    if not parsed["rows"] or not parsed["date"]:
        return None, None
    rows = [
        {
            "ngay": parsed["date"],
            "loai": r["key"],
            "installed_MW": rnum(r["installed_mw"], 1),
            "midday_MW": rnum(r["midday_mw"], 1),
            "evening_MW": rnum(r["evening_mw"], 1),
        }
        for r in parsed["rows"]
    ]
    return parsed, rows


def fetch_snapshots(d1, d0):
    wk_start = d1 - timedelta(days=d1.weekday())
    wk_end = wk_start + timedelta(days=6)
    snap = {
        "updated_at_vn": datetime.now(VN_TZ).isoformat(timespec="minutes"),
        "d1": d1.isoformat(),
        "d0": d0.isoformat(),
        "nltt_week": [wk_start.isoformat(), wk_end.isoformat()],
    }

    try:
        arr = (get_json(f"/Dashboard/GetBcsxChartDataPhanBoTheoLoaiHinh?ngay={fmt_vn(d1)}").get("result")) or []
        snap["bcsx_by_type_mwh"] = [
            {"key": map_label(TYPE_LABEL_ZH, x.get("category"))[0],
             "label": map_label(TYPE_LABEL_ZH, x.get("category"))[1],
             "value": round(float(x.get("value") or 0), 2)}
            for x in arr
        ]
    except Exception as e:
        print(f"  [快照警告] bcsx_by_type_mwh 失敗：{e}", flush=True)

    try:
        arr = (get_json(f"/Dashboard/GetBcsxChartDataPhanBoTheoChuSoHuu?ngay={fmt_vn(d1)}").get("result")) or []
        snap["bcsx_by_owner_mwh"] = [
            {"key": map_label(OWNER_LABEL_ZH, x.get("category"))[0],
             "label": map_label(OWNER_LABEL_ZH, x.get("category"))[1],
             "value": round(float(x.get("value") or 0), 2)}
            for x in arr
        ]
    except Exception as e:
        print(f"  [快照警告] bcsx_by_owner_mwh 失敗：{e}", flush=True)

    try:
        arr = ((get_json(f"/Dashboard/GetPhanBoNltt?tungay={fmt_vn(wk_start)}&denngay={fmt_vn(wk_end)}").get("result") or {}).get("data")) or []
        snap["nltt_plant_counts"] = [
            {"key": map_label(TYPE_LABEL_ZH, x.get("name"))[0],
             "label": map_label(TYPE_LABEL_ZH, x.get("name"))[1],
             "count": int(round(float(x.get("value") or 0)))}
            for x in arr
        ]
    except Exception as e:
        print(f"  [快照警告] nltt_plant_counts 失敗：{e}", flush=True)

    try:
        arr = (((get_json("/api/services/app/Pages/GetChartNguonDien").get("result") or {}).get("data")) or {}).get("nguonDiens") or []
        snap["htd_source_mix_mw"] = [
            {"key": map_label(TYPE_LABEL_ZH, x.get("tenNguon"))[0],
             "label": map_label(TYPE_LABEL_ZH, x.get("tenNguon"))[1],
             "capacity_mw": round(float(x.get("congSuat") or 0), 2)}
            for x in arr
        ]
    except Exception as e:
        print(f"  [快照警告] htd_source_mix_mw 失敗：{e}", flush=True)

    try:
        snap["htd_dispatch_actual"] = parse_htd_cong_suat_html(http_get(f"/HTDCongSuatHD?day={fmt_vn(d0)}"))
    except Exception as e:
        print(f"  [快照警告] htd_dispatch_actual 失敗：{e}", flush=True)

    try:
        snap["htd_ops_summary"] = parse_htd_thong_so_html(http_get(f"/HTDThongSoVH?day={fmt_vn(d0)}"))
    except Exception as e:
        print(f"  [快照警告] htd_ops_summary 失敗：{e}", flush=True)

    try:
        snap["ttd_dispatch_forecast"] = parse_ttd_cong_suat_html(http_get(f"/TTDCongSuatHD?day={fmt_vn(d0)}"))
    except Exception as e:
        print(f"  [快照警告] ttd_dispatch_forecast 失敗：{e}", flush=True)

    return snap


def week_starts_between(d_start, d_end):
    cur = d_start - timedelta(days=d_start.weekday())
    out = []
    while cur <= d_end:
        out.append(cur)
        cur += timedelta(days=7)
    return out


def main():
    today_vn = datetime.now(VN_TZ).date()
    d1 = today_vn - timedelta(days=1)

    ap = argparse.ArgumentParser()
    ap.add_argument("--from", dest="start", default=os.environ.get("EXTRA_START") or os.environ.get("NSMO_START") or "2026-01-01")
    ap.add_argument("--refresh", type=int, default=int(os.environ.get("REFRESH_DAYS", "2")))
    ap.add_argument("--cap-backfill-days", type=int, default=int(os.environ.get("CAP_BACKFILL_DAYS", "30")),
                    help="裝置容量表回補天數（避免初次執行過久）")
    ap.add_argument("--sleep", type=float, default=0.5)
    ap.add_argument("--budget-min", type=float, default=float(os.environ.get("EXTRA_BUDGET_MIN", "25")))
    args = ap.parse_args()

    t0 = time.time()
    d_start = date.fromisoformat(args.start)
    print(f"起始日期：{d_start}（d1={d1}, d0={today_vn}, sleep={args.sleep}s）", flush=True)
    nltt_data = load_by_day(NLTT_PATH)
    mtmn_data = load_by_day(MTMN_PATH)
    fc_data = load_by_day(FC_PATH)
    price_data = load_by_day(PRICE_PATH)
    cap_data = load_by_day(CAP_PATH)

    errors = []
    ok_counts = {"nltt": 0, "mtmn_wk": 0, "fc": 0, "price": 0, "cap": 0}

    def out_of_time():
        return (time.time() - t0) > args.budget_min * 60

    def save_all():
        save_by_day(NLTT_PATH, NLTT_COLS, nltt_data)
        save_by_day(MTMN_PATH, MTMN_COLS, mtmn_data, sort_key=lambda r: hour_key(r["gio"]))
        save_by_day(FC_PATH, FC_COLS, fc_data, sort_key=lambda r: hour_key(r["gio"]))
        save_by_day(PRICE_PATH, PRICE_COLS, price_data, sort_key=lambda r: hour_key(r["gio"]))
        save_by_day(CAP_PATH, CAP_COLS, cap_data)
        meta = {
            "nguon": BASE + "/dashboard/tonghop",
            "updated_at_vn": datetime.now(VN_TZ).isoformat(timespec="minutes"),
        }
        for nm, store in (
            ("nltt_daily.csv", nltt_data),
            ("mtmn_30m.csv", mtmn_data),
            ("htd_forecast_30m.csv", fc_data),
            ("ttd_price_30m.csv", price_data),
            ("capacity_daily.csv", cap_data),
        ):
            ds = sorted(store)
            meta[nm] = {"so_ngay": len(ds), "ngay_dau": ds[0] if ds else None, "ngay_cuoi": ds[-1] if ds else None}
        with open(META_EXTRA_PATH, "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False, indent=1)

    # 1. 快照優先更新（最新一次執行必備）
    print(f"[1/5] 更新最新快照（d1={d1}, d0={today_vn}）…", flush=True)
    snap = fetch_snapshots(d1, today_vn)
    prev_snap = {}
    if os.path.exists(SNAP_PATH):
        try:
            with open(SNAP_PATH, encoding="utf-8") as f:
                prev_snap = json.load(f)
        except Exception:
            prev_snap = {}
    for k, v in prev_snap.items():
        if k not in snap or not snap[k]:
            snap[k] = v
    os.makedirs(DATA, exist_ok=True)
    with open(SNAP_PATH, "w", encoding="utf-8") as f:
        json.dump(snap, f, ensure_ascii=False, indent=1)

    # 同時把今日的總裝置容量寫入 capacity_daily.csv
    t_cap = snap.get("ttd_dispatch_forecast") or {}
    if t_cap.get("date") and t_cap.get("rows"):
        cap_data[t_cap["date"]] = [
            {"ngay": t_cap["date"], "loai": r["key"], "installed_MW": rnum(r["installed_mw"], 1),
             "midday_MW": rnum(r["midday_mw"], 1), "evening_MW": rnum(r["evening_mw"], 1)}
            for r in t_cap["rows"]
        ]
        ok_counts["cap"] += 1

    # 2. NLTT 每日運轉資料 + MTMN 30 分鐘（以 ISO 週抓取，一年只要 52 次）
    need_nltt = []
    cur = d_start
    while cur <= d1:
        k = cur.isoformat()
        if k not in nltt_data or (d1 - cur).days < args.refresh or nltt_data[k][0].get("rooftop_gen_gwh") in ("", None):
            need_nltt.append(cur)
        cur += timedelta(days=1)
    need_nltt = sorted(need_nltt, key=lambda d: ((d1 - d).days > max(args.refresh, 1), -d.toordinal()))
    print(f"[2/5] NLTT 每日：需抓取 {len(need_nltt)} 天…", flush=True)
    streak = 0
    for i, d in enumerate(need_nltt, 1):
        if out_of_time():
            print("  已達時間上限，保留進度。", flush=True)
            break
        try:
            row = fetch_nltt_day(d)
            streak = 0
            if row:
                prev = nltt_data.get(d.isoformat())
                if prev:
                    for wk_col in ("rooftop_gen_gwh", "nltt_all_pmax_MW"):
                        if row.get(wk_col) in ("", None) and prev[0].get(wk_col) not in ("", None):
                            row[wk_col] = prev[0][wk_col]
                nltt_data[d.isoformat()] = [row]
                ok_counts["nltt"] += 1
        except Exception as e:
            errors.append(f"nltt {d}: {e}")
            streak += 1
            if streak >= 5:
                save_all()
                print("  NLTT 連續失敗 5 次，中止此段。", flush=True)
                break
        if i % 20 == 0:
            save_all()
            print(f"  NLTT 進度 {i}/{len(need_nltt)}", flush=True)
        time.sleep(args.sleep)

    weeks = week_starts_between(d_start, d1)
    need_weeks = []
    for ws in weeks:
        we = ws + timedelta(days=6)
        end_chk = min(we, d1)
        is_recent = (d1 - we).days <= 7
        missing_mtmn = any(
            (ws + timedelta(days=j)).isoformat() not in mtmn_data
            or len(mtmn_data[(ws + timedelta(days=j)).isoformat()]) < 48
            for j in range((end_chk - ws).days + 1)
        )
        missing_wk = any(
            (ws + timedelta(days=j)).isoformat() in nltt_data
            and nltt_data[(ws + timedelta(days=j)).isoformat()][0].get("nltt_all_pmax_MW") in ("", None)
            for j in range((end_chk - ws).days + 1)
        )
        if is_recent or missing_mtmn or missing_wk:
            need_weeks.append((ws, we))
    need_weeks = sorted(need_weeks, key=lambda pair: ((d1 - pair[1]).days > 7, -pair[0].toordinal()))
    print(f"[3/5] 屋頂光電 MTMN 與 NLTT 週資料：需抓取 {len(need_weeks)} 週…", flush=True)
    streak = 0
    for i, (ws, we) in enumerate(need_weeks, 1):
        if out_of_time():
            print("  已達時間上限，保留進度。", flush=True)
            break
        try:
            apply_nltt_week(ws, we, nltt_data)
            wk_mtmn = fetch_mtmn_week(ws, we)
            for d_iso, rows in wk_mtmn.items():
                if d_iso <= d1.isoformat():
                    mtmn_data[d_iso] = rows
            ok_counts["mtmn_wk"] += 1
            streak = 0
        except Exception as e:
            errors.append(f"mtmn {ws}: {e}")
            streak += 1
            if streak >= 5:
                save_all()
                print("  MTMN 連續失敗 5 次，中止此段。", flush=True)
                break
        if i % 10 == 0:
            save_all()
            print(f"  週資料進度 {i}/{len(need_weeks)}", flush=True)
        time.sleep(args.sleep)

    # 3. HTĐ 預測負載 & TTĐ 邊際電價（優先抓 d0 當日，再補歷史）
    def plan_30m(store):
        items = []
        cur_d = d_start
        while cur_d <= today_vn:
            k = cur_d.isoformat()
            if cur_d == today_vn or (today_vn - cur_d).days <= args.refresh or k not in store or len(store[k]) < 48:
                items.append(cur_d)
            cur_d += timedelta(days=1)
        return sorted(items, key=lambda d: ((today_vn - d).days > max(args.refresh, 1), -d.toordinal()))

    need_fc = plan_30m(fc_data)
    need_pr = plan_30m(price_data)
    print(f"[4/5] HTĐ 預測負載（{len(need_fc)} 天）、TTĐ 邊際電價（{len(need_pr)} 天）…", flush=True)
    for label, todo, fn, store, key_cnt in (
        ("HTĐ 預測負載", need_fc, fetch_htd_forecast, fc_data, "fc"),
        ("TTĐ 邊際電價", need_pr, fetch_ttd_price, price_data, "price"),
    ):
        streak = 0
        for i, d in enumerate(todo, 1):
            if out_of_time():
                print(f"  {label} 已達時間上限，保留進度。", flush=True)
                break
            try:
                rows = fn(d)
                streak = 0
                if rows:
                    store[d.isoformat()] = rows
                    ok_counts[key_cnt] += 1
            except Exception as e:
                errors.append(f"{key_cnt} {d}: {e}")
                streak += 1
                if streak >= 5:
                    save_all()
                    print(f"  {label} 連續失敗 5 次，中止此段。", flush=True)
                    break
            if i % 25 == 0:
                save_all()
                print(f"  {label} 進度 {i}/{len(todo)}", flush=True)
            time.sleep(args.sleep)

    # 4. TTDCongSuatHD 歷史總裝置容量表（預設補近 30 天 + 今日）
    cap_start = max(d_start, today_vn - timedelta(days=args.cap_backfill_days))
    need_cap = []
    cur = cap_start
    while cur <= today_vn:
        if cur.isoformat() not in cap_data:
            need_cap.append(cur)
        cur += timedelta(days=1)
    need_cap.reverse()
    print(f"[5/5] 總裝置容量歷史表：需探測 {len(need_cap)} 天…", flush=True)
    streak = 0
    for d in need_cap:
        if out_of_time():
            break
        try:
            parsed, rows = fetch_capacity_day(d)
            streak = 0
            if parsed and rows:
                # 寫入 HTML 內文實際標註的日期（避免 NSMO 後端 off-by-one 偏移）
                if parsed["date"] not in cap_data:
                    cap_data[parsed["date"]] = rows
                    ok_counts["cap"] += 1
        except Exception as e:
            errors.append(f"cap {d}: {e}")
            streak += 1
            if streak >= 5:
                save_all()
                print("  裝置容量 連續失敗 5 次，中止此段。", flush=True)
                break
        time.sleep(args.sleep)

    save_all()
    print(
        f"完成：NLTT {ok_counts['nltt']} 天、MTMN/週 {ok_counts['mtmn_wk']} 週、"
        f"預測負載 {ok_counts['fc']} 天、邊際電價 {ok_counts['price']} 天、"
        f"裝置容量 {ok_counts['cap']} 天；錯誤 {len(errors)}。",
        flush=True,
    )
    if errors:
        for msg in errors[:10]:
            print("  錯誤：", msg, flush=True)
    if errors and sum(ok_counts.values()) == 0:
        sys.exit(1)


if __name__ == "__main__":
    main()
