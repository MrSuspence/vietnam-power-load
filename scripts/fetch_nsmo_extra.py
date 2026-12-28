#!/usr/bin/env python3
"""
從 NSMO 綜合儀表板抓取其餘 13 個端點（NLTT 再生能源、HTĐ 電力系統、TTĐ 電力市場、
以及 BCSX 分布統計），寫入 docs/data/：

歷史累積 CSV：
  - nltt_daily.csv         : 每日再生能源發電量（GWh）、P max（MW）、商轉裝置容量 P COD（MW）
  - mtmn_30m.csv           : 五大配電公司屋頂型光電 30 分鐘出力（MW）
  - htd_forecast_30m.csv   : HTĐ 預測負載 30 分鐘曲線（MW）
  - ttd_price_30m.csv      : TTĐ 系統與分區邊際電價 30 分鐘曲線（đ/kWh）
  - capacity_daily.csv     : 每日總裝置容量與午間低谷／晚間尖峰預計調度出力（MW，取自 TTDCongSuatHD）
  - htd_dispatch_daily.csv : 每日實際午間低谷／晚間尖峰調度出力（MW，取自 HTDCongSuatHD）
  - htd_ops_daily.csv      : 每日運轉參數摘要（商轉／發電端 Pmax 與各電源 GWh，取自 HTDThongSoVH）

最新快照 JSON（覆寫更新，避免 repo 歷史膨脹）：
  - latest_snapshot.json : BCSX 電源與業主占比（API 實際單位為日 MWh）、NLTT 電廠座數、
                           HTĐ 電源結構快照、HTD/TTD 最新調度表與運轉參數摘要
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
HTD_ACT_PATH = os.path.join(DATA, "htd_dispatch_daily.csv")
HTD_OPS_PATH = os.path.join(DATA, "htd_ops_daily.csv")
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
HTD_ACT_COLS = ["ngay", "loai", "midday_MW", "evening_MW"]
HTD_OPS_COLS = [
    "ngay",
    "comm_pmax_MW", "comm_pmax_time", "comm_energy_GWh",
    "gen_pmax_MW", "gen_pmax_time", "gen_energy_GWh",
    "hydro_GWh", "coal_GWh", "gas_do_GWh", "oil_GWh", "wind_GWh",
    "solar_farm_GWh", "rooftop_comm_GWh", "rooftop_gen_GWh", "import_GWh", "other_GWh",
]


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


def http_get(path, retries=6):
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


def htd_act_rows_from_parsed(parsed):
    if not parsed or not parsed.get("date") or not parsed.get("rows"):
        return None
    return [
        {
            "ngay": parsed["date"],
            "loai": r["key"],
            "midday_MW": rnum(r["midday_mw"], 1),
            "evening_MW": rnum(r["evening_mw"], 1),
        }
        for r in parsed["rows"]
    ]


def htd_ops_row_from_parsed(parsed):
    if not parsed or not parsed.get("date"):
        return None
    comm = parsed.get("commercial") or {}
    gen = parsed.get("generator") or {}
    breakdown = parsed.get("breakdown") or []
    if not comm and not gen and not breakdown:
        return None
    row = {c: "" for c in HTD_OPS_COLS}
    row["ngay"] = parsed["date"]
    row["comm_pmax_MW"] = rnum(comm.get("pmax_mw"), 1)
    row["comm_pmax_time"] = comm.get("pmax_time") or ""
    row["comm_energy_GWh"] = rnum(comm.get("energy_gwh"), 1)
    row["gen_pmax_MW"] = rnum(gen.get("pmax_mw"), 1)
    row["gen_pmax_time"] = gen.get("pmax_time") or ""
    row["gen_energy_GWh"] = rnum(gen.get("energy_gwh"), 1)
    for item in breakdown:
        col = f"{item['key']}_GWh"
        if col in row:
            row[col] = rnum(item.get("energy_gwh"), 1)
    return row


def fetch_htd_act_day(target_d):
    # NSMO 的 /HTDCongSuatHD?day=D 回傳 D-1 報表，故查詢 target_d + 1 天
    parsed = parse_htd_cong_suat_html(http_get(f"/HTDCongSuatHD?day={fmt_vn(target_d + timedelta(days=1))}"))
    return parsed, htd_act_rows_from_parsed(parsed)


def fetch_htd_ops_day(target_d):
    # NSMO 的 /HTDThongSoVH?day=D 回傳 D-1 報表，故查詢 target_d + 1 天
    parsed = parse_htd_thong_so_html(http_get(f"/HTDThongSoVH?day={fmt_vn(target_d + timedelta(days=1))}"))
    return parsed, htd_ops_row_from_parsed(parsed)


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
    ap.add_argument("--cap-backfill-days", type=int, default=int(os.environ.get("CAP_BACKFILL_DAYS", "0")),
                    help="裝置容量表回補天數（0 表示跟隨 --from / NSMO_START）")
    ap.add_argument("--sleep", type=float, default=0.5)
    ap.add_argument("--budget-min", type=float, default=float(os.environ.get("EXTRA_BUDGET_MIN", "90")))
    args = ap.parse_args()

    t0 = time.time()
    total_deadline = t0 + args.budget_min * 60
    d_start = date.fromisoformat(args.start)
    print(f"起始日期：{d_start}（d1={d1}, d0={today_vn}, sleep={args.sleep}s, budget={args.budget_min:.0f}m）", flush=True)
    nltt_data = load_by_day(NLTT_PATH)
    mtmn_data = load_by_day(MTMN_PATH)
    fc_data = load_by_day(FC_PATH)
    price_data = load_by_day(PRICE_PATH)
    cap_data = load_by_day(CAP_PATH)
    htd_act_data = load_by_day(HTD_ACT_PATH)
    htd_ops_data = load_by_day(HTD_OPS_PATH)

    errors = []
    ok_counts = {"nltt": 0, "mtmn_wk": 0, "fc": 0, "price": 0, "cap": 0, "htd_act": 0, "htd_ops": 0}

    def save_all():
        save_by_day(NLTT_PATH, NLTT_COLS, nltt_data)
        save_by_day(MTMN_PATH, MTMN_COLS, mtmn_data, sort_key=lambda r: hour_key(r["gio"]))
        save_by_day(FC_PATH, FC_COLS, fc_data, sort_key=lambda r: hour_key(r["gio"]))
        save_by_day(PRICE_PATH, PRICE_COLS, price_data, sort_key=lambda r: hour_key(r["gio"]))
        save_by_day(CAP_PATH, CAP_COLS, cap_data)
        save_by_day(HTD_ACT_PATH, HTD_ACT_COLS, htd_act_data)
        save_by_day(HTD_OPS_PATH, HTD_OPS_COLS, htd_ops_data)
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
            ("htd_dispatch_daily.csv", htd_act_data),
            ("htd_ops_daily.csv", htd_ops_data),
        ):
            ds = sorted(store)
            meta[nm] = {"so_ngay": len(ds), "ngay_dau": ds[0] if ds else None, "ngay_cuoi": ds[-1] if ds else None}
        with open(META_EXTRA_PATH, "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False, indent=1)

    def run_stage(label, items, handler, deadline, save_every=20, key_err=None):
        if not items:
            return [], False
        streak = 0
        ran = 0
        leftover = []
        aborted = False
        for i, item in enumerate(items, 1):
            if time.time() >= deadline:
                leftover = list(items[i - 1:])
                print(f"  {label} 已達本階段時間上限，保留進度（尚餘 {len(leftover)} 筆）。", flush=True)
                break
            ran += 1
            try:
                handler(item)
                streak = 0
            except Exception as e:
                tag = item[0] if isinstance(item, tuple) else item
                errors.append(f"{key_err} {tag}: {e}")
                streak += 1
                if streak >= 5:
                    aborted = True
                    leftover = []
                    save_all()
                    print(f"  {label} 連續失敗 5 次，中止此段。", flush=True)
                    break
            if save_every and i % save_every == 0:
                save_all()
                print(f"  {label} 進度 {i}/{len(items)}", flush=True)
            time.sleep(args.sleep)
        if ran:
            save_all()
        return leftover, aborted

    def handle_nltt(d):
        row = fetch_nltt_day(d)
        if row:
            prev = nltt_data.get(d.isoformat())
            if prev:
                for wk_col in ("rooftop_gen_gwh", "nltt_all_pmax_MW"):
                    if row.get(wk_col) in ("", None) and prev[0].get(wk_col) not in ("", None):
                        row[wk_col] = prev[0][wk_col]
            nltt_data[d.isoformat()] = [row]
            ok_counts["nltt"] += 1

    def handle_week(item):
        ws, we, do_mtmn, do_wk = item
        if do_wk:
            apply_nltt_week(ws, we, nltt_data)
        if do_mtmn:
            wk_mtmn = fetch_mtmn_week(ws, we)
            for d_iso, rows in wk_mtmn.items():
                if d_iso <= d1.isoformat():
                    mtmn_data[d_iso] = rows
        ok_counts["mtmn_wk"] += 1

    def handle_fc(d):
        rows = fetch_htd_forecast(d)
        if rows:
            fc_data[d.isoformat()] = rows
            ok_counts["fc"] += 1

    def handle_pr(d):
        rows = fetch_ttd_price(d)
        if rows:
            price_data[d.isoformat()] = rows
            ok_counts["price"] += 1

    def handle_cap(d):
        parsed, rows = fetch_capacity_day(d)
        if parsed and rows:
            # 寫入 HTML 內文實際標註的日期（避免 NSMO 後端 off-by-one 偏移）
            d_iso = parsed["date"]
            is_recent_cap = (today_vn - date.fromisoformat(d_iso)).days <= args.refresh
            if d_iso not in cap_data or is_recent_cap:
                cap_data[d_iso] = rows
                ok_counts["cap"] += 1

    def handle_htd_act(d):
        parsed, rows = fetch_htd_act_day(d)
        if parsed and rows:
            d_iso = parsed["date"]
            if d_iso not in htd_act_data or (d1 - date.fromisoformat(d_iso)).days < args.refresh:
                htd_act_data[d_iso] = rows
                ok_counts["htd_act"] += 1

    def handle_htd_ops(d):
        parsed, row = fetch_htd_ops_day(d)
        if parsed and row:
            d_iso = parsed["date"]
            if d_iso not in htd_ops_data or (d1 - date.fromisoformat(d_iso)).days < args.refresh:
                htd_ops_data[d_iso] = [row]
                ok_counts["htd_ops"] += 1

    # 1. 快照優先更新（最新一次執行必備）
    print(f"[階段 1] 更新最新快照與近期資料（d1={d1}, d0={today_vn}）…", flush=True)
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

    # 同時把快照中的最新報表寫入對應歷史 CSV
    t_cap = snap.get("ttd_dispatch_forecast") or {}
    if t_cap.get("date") and t_cap.get("rows"):
        cap_data[t_cap["date"]] = [
            {"ngay": t_cap["date"], "loai": r["key"], "installed_MW": rnum(r["installed_mw"], 1),
             "midday_MW": rnum(r["midday_mw"], 1), "evening_MW": rnum(r["evening_mw"], 1)}
            for r in t_cap["rows"]
        ]
        ok_counts["cap"] += 1

    act_rows_snap = htd_act_rows_from_parsed(snap.get("htd_dispatch_actual"))
    if act_rows_snap:
        htd_act_data[snap["htd_dispatch_actual"]["date"]] = act_rows_snap
        ok_counts["htd_act"] += 1

    ops_row_snap = htd_ops_row_from_parsed(snap.get("htd_ops_summary"))
    if ops_row_snap:
        htd_ops_data[snap["htd_ops_summary"]["date"]] = [ops_row_snap]
        ok_counts["htd_ops"] += 1

    # 整理各資料集的待抓清單（拆分為「近期」與「歷史」，皆由新到舊排序）
    recent_nltt, hist_nltt = [], []
    cur = d_start
    while cur <= d1:
        k = cur.isoformat()
        is_recent = (d1 - cur).days < args.refresh
        if is_recent:
            recent_nltt.append(cur)
        elif k not in nltt_data:
            hist_nltt.append(cur)
        cur += timedelta(days=1)
    recent_nltt.sort(reverse=True)
    hist_nltt.sort(reverse=True)

    weeks = week_starts_between(d_start, d1)
    recent_weeks = []
    for ws in weeks:
        we = ws + timedelta(days=6)
        if (d1 - we).days <= 7:
            recent_weeks.append((ws, we, True, True))
    recent_weeks.sort(key=lambda item: -item[0].toordinal())

    done_week_keys = set()

    def compute_hist_weeks():
        out = []
        for ws in week_starts_between(d_start, d1):
            we = ws + timedelta(days=6)
            start_chk = max(ws, d_start)
            end_chk = min(we, d1)
            if (d1 - we).days <= 7 or start_chk > end_chk:
                continue
            missing_mtmn = any(
                (start_chk + timedelta(days=j)).isoformat() not in mtmn_data
                or len(mtmn_data[(start_chk + timedelta(days=j)).isoformat()]) < 48
                for j in range((end_chk - start_chk).days + 1)
            )
            missing_wk = any(
                (start_chk + timedelta(days=j)).isoformat() in nltt_data
                and (
                    nltt_data[(start_chk + timedelta(days=j)).isoformat()][0].get("nltt_all_pmax_MW") in ("", None)
                    or nltt_data[(start_chk + timedelta(days=j)).isoformat()][0].get("rooftop_gen_gwh") in ("", None)
                )
                for j in range((end_chk - start_chk).days + 1)
            )
            if (missing_mtmn or missing_wk) and (ws, missing_mtmn, missing_wk) not in done_week_keys:
                out.append((ws, we, missing_mtmn, missing_wk))
        out.sort(key=lambda item: -item[0].toordinal())
        return out

    def split_30m(store):
        recent, hist = [], []
        cur_d = d_start
        while cur_d <= today_vn:
            k = cur_d.isoformat()
            is_recent = cur_d == today_vn or (today_vn - cur_d).days <= args.refresh
            if is_recent:
                recent.append(cur_d)
            elif k not in store or len(store[k]) < 48:
                hist.append(cur_d)
            cur_d += timedelta(days=1)
        recent.sort(reverse=True)
        hist.sort(reverse=True)
        return recent, hist

    def split_d1_daily(store):
        recent, hist = [], []
        cur_d = d_start
        while cur_d <= d1:
            k = cur_d.isoformat()
            if (d1 - cur_d).days < args.refresh:
                recent.append(cur_d)
            elif k not in store:
                hist.append(cur_d)
            cur_d += timedelta(days=1)
        recent.sort(reverse=True)
        hist.sort(reverse=True)
        return recent, hist

    recent_fc, hist_fc = split_30m(fc_data)
    recent_pr, hist_pr = split_30m(price_data)
    recent_htd_act, hist_htd_act = split_d1_daily(htd_act_data)
    recent_htd_ops, hist_htd_ops = split_d1_daily(htd_ops_data)

    cap_start = max(d_start, today_vn - timedelta(days=args.cap_backfill_days)) if args.cap_backfill_days > 0 else d_start
    recent_cap, hist_cap = [], []
    cur = cap_start
    while cur <= today_vn:
        if cur.isoformat() not in cap_data:
            if (today_vn - cur).days <= args.refresh:
                recent_cap.append(cur)
            else:
                hist_cap.append(cur)
        cur += timedelta(days=1)
    recent_cap.sort(reverse=True)
    hist_cap.sort(reverse=True)
    if cap_start.isoformat() not in cap_data:
        prev_cap = cap_start - timedelta(days=1)
        if prev_cap not in hist_cap and prev_cap not in recent_cap:
            hist_cap.append(prev_cap)

    # 階段 1：優先抓完所有資料集的近期資料（確保 4 個分頁都有最新畫面）
    print(
        f"  近期清單：NLTT {len(recent_nltt)} 天、週資料 {len(recent_weeks)} 週、"
        f"預測負載 {len(recent_fc)} 天、邊際電價 {len(recent_pr)} 天、"
        f"裝置容量 {len(recent_cap)} 天、實際調度 {len(recent_htd_act)} 天、運轉摘要 {len(recent_htd_ops)} 天",
        flush=True,
    )
    run_stage("NLTT 每日(近期)", recent_nltt, handle_nltt, total_deadline, save_every=20, key_err="nltt")
    run_stage("屋頂光電 MTMN / NLTT 週(近期)", recent_weeks, handle_week, total_deadline, save_every=10, key_err="mtmn")
    run_stage("HTĐ 預測負載(近期)", recent_fc, handle_fc, total_deadline, save_every=25, key_err="fc")
    run_stage("TTĐ 邊際電價(近期)", recent_pr, handle_pr, total_deadline, save_every=25, key_err="price")
    run_stage("總裝置容量(近期)", recent_cap, handle_cap, total_deadline, save_every=10, key_err="cap")
    run_stage("HTĐ 實際尖離峰調度(近期)", recent_htd_act, handle_htd_act, total_deadline, save_every=10, key_err="htd_act")
    run_stage("HTĐ 日運轉參數摘要(近期)", recent_htd_ops, handle_htd_ops, total_deadline, save_every=10, key_err="htd_ops")
    save_all()

    # 階段 2：剩餘時間依「待補筆數 × 請求權重」按比例分配配額，並支援多輪滾動將未用完時間回填給未完成清單
    # 注意：NLTT 每日(歷史) 排在 週資料(歷史) 之前，並動態重算週清單，確保當次新抓的 NLTT 日期立刻補上屋頂發電端與含屋頂 Pmax。
    nltt_stage = ["NLTT 每日(歷史)", list(hist_nltt), handle_nltt, 20, "nltt", 2]
    hist_stages = [
        ["TTĐ 邊際電價(歷史)", list(hist_pr), handle_pr, 25, "price", 1],
        nltt_stage,
        ["屋頂光電 MTMN / NLTT 週(歷史)", compute_hist_weeks, handle_week, 10, "mtmn", 2],
        ["HTĐ 預測負載(歷史)", list(hist_fc), handle_fc, 25, "fc", 1],
        ["總裝置容量(歷史)", list(hist_cap), handle_cap, 20, "cap", 1],
        ["HTĐ 實際尖離峰調度(歷史)", list(hist_htd_act), handle_htd_act, 20, "htd_act", 1],
        ["HTĐ 日運轉參數摘要(歷史)", list(hist_htd_ops), handle_htd_ops, 20, "htd_ops", 1],
    ]
    mtmn_aborted = False
    pass_no = 1
    while (total_deadline - time.time()) > 15:
        pending = [
            s for s in hist_stages
            if ((not mtmn_aborted and (bool(s[1]()) or bool(nltt_stage[1]))) if callable(s[1]) else bool(s[1]))
        ]
        if not pending:
            break
        made_progress = False
        print(
            f"[階段 2 - 第 {pass_no} 輪] 歷史回補（共 {len(pending)} 個資料集待補，剩餘 {(total_deadline - time.time()) / 60:.1f} 分鐘）…",
            flush=True,
        )
        for idx, stage in enumerate(pending):
            label, items_or_fn, handler, save_every, key_err, weight = stage
            items = items_or_fn() if callable(items_or_fn) else items_or_fn
            if not items:
                continue
            rem = total_deadline - time.time()
            if rem <= 10:
                print("  已達總時間上限，結束歷史回補。", flush=True)
                break
            my_work = len(items) * weight
            later_work = 0
            for s in pending[idx + 1:]:
                if callable(s[1]):
                    est = max(len(s[1]()), (len(nltt_stage[1]) + 6) // 7)
                    later_work += est * s[5]
                else:
                    later_work += len(s[1]) * s[5]
            total_work = my_work + later_work
            alloc = rem if total_work <= 0 else rem * (my_work / total_work)
            alloc = min(rem, max(60.0, alloc))
            if later_work > 0 and rem > 120:
                alloc = min(alloc, rem - min(60.0, rem / 2))
            print(f"  [回補 {idx + 1}/{len(pending)}] {label}：待補 {len(items)} 筆（配額 {alloc / 60:.1f} 分鐘）…", flush=True)
            leftover, aborted = run_stage(label, items, handler, time.time() + alloc, save_every=save_every, key_err=key_err)
            if aborted or len(leftover) < len(items):
                made_progress = True
            if callable(items_or_fn):
                if aborted:
                    mtmn_aborted = True
                else:
                    leftover_set = set(leftover)
                    for it in items:
                        if it not in leftover_set:
                            done_week_keys.add((it[0], it[2], it[3]))
            else:
                stage[1] = leftover
        if not made_progress:
            break
        pass_no += 1

    save_all()
    print(
        f"完成：NLTT {ok_counts['nltt']} 天、MTMN/週 {ok_counts['mtmn_wk']} 週、"
        f"預測負載 {ok_counts['fc']} 天、邊際電價 {ok_counts['price']} 天、"
        f"裝置容量 {ok_counts['cap']} 天、實際調度 {ok_counts['htd_act']} 天、"
        f"運轉摘要 {ok_counts['htd_ops']} 天；錯誤 {len(errors)}。",
        flush=True,
    )
    if errors:
        for msg in errors[:10]:
            print("  錯誤：", msg, flush=True)
    if errors and sum(ok_counts.values()) == 0:
        sys.exit(1)


if __name__ == "__main__":
    main()
