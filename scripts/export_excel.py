#!/usr/bin/env python3
"""
將 NSMO 資料（docs/data/*.csv）匯出為一份全中文 Excel 檔案，並一併匯出中文檔名與中文表頭的 CSV
（UTF-8 with BOM，Excel 直接開啟不會亂碼）到 EXCEL_DIR 資料夾。僅使用 Python 標準函式庫（>= 3.8），
不需安裝 openpyxl。

    set EXCEL_DIR=D:\\OneDrive\\...\\NSMO_Export
    python scripts/export_excel.py

工作表（有資料時自動加入）：
  使用說明、每日彙總、每月彙總、30分鐘負載、30分鐘發電結構、
  總裝置容量與調度、再生能源每日、屋頂光電_30分鐘、預測負載_30分鐘、邊際電價_30分鐘、
  實際尖離峰調度、日運轉參數摘要。
"""
import csv
import json
import os
import shutil
import sys
import tempfile
import time
import zipfile
from collections import OrderedDict, defaultdict
from datetime import date, datetime, timedelta, timezone
from xml.sax.saxutils import escape

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "docs", "data")
OUT_DIR = os.environ.get("EXCEL_DIR", "").strip().strip('"')
OUT_NAME = os.environ.get("EXCEL_NAME", "NSMO_越南電力系統運轉資料.xlsx")
VN_TZ = timezone(timedelta(hours=7))

NGUON = OrderedDict([
    ("nd_than", "燃煤發電"), ("tbk_khi", "燃氣渦輪(氣)"), ("tbk_dau", "燃氣渦輪(油)"),
    ("nd_dau_fo", "重油發電(FO)"), ("nd_dau_do", "柴油發電(DO)"), ("nd_khac", "其他火力"),
    ("thuy_dien", "水力發電"), ("nhap_khau_tq", "自中國購電"), ("sinh_khoi", "生質能"),
    ("dien_gio", "風力發電"), ("mt_farm", "地面型光電"), ("mt_mai_nha", "屋頂型光電"),
    ("khac_chua_phan_loai", "其他(未分類)"),
])
NLTT = ["sinh_khoi", "dien_gio", "mt_farm", "mt_mai_nha"]
THU = ["週一", "週二", "週三", "週四", "週五", "週六", "週日"]
CAP_LABELS = {
    "total": "全國合計", "hydro": "水力發電", "coal": "燃煤發電", "gas": "燃氣發電",
    "oil": "燃油發電", "biomass": "生質能", "solar_farm": "地面型光電", "wind": "風力發電",
    "solar_rooftop": "屋頂型光電", "other": "其他",
}
HTD_ACT_LABELS = {
    "total_comm": "全國＋屋頂光電（商轉推估）", "total_gen": "全國＋屋頂光電（發電端推估）",
    "hydro": "水力發電", "coal": "燃煤發電", "gas_do": "燃氣渦輪（天然氣＋柴油）",
    "oil": "燃油發電", "wind": "風力發電", "solar_farm": "地面型光電",
    "rooftop_comm": "屋頂型光電（商轉推估）", "rooftop_gen": "屋頂型光電（發電端推估）",
    "import": "進口電力", "other": "其他（生質能、南部柴油等）",
}
MTMN_UTILS = ["EVNHCMC", "EVNHANOI", "EVNCPC", "EVNSPC", "EVNNPC"]

# 儲存格樣式（對應 styles.xml 索引）
S_HDR, S_DATE, S_INT, S_DEC, S_PCT, S_TXT, S_TITLE = 1, 2, 3, 4, 5, 6, 7


# ---------------------------------------------------------------- 精簡版 xlsx 產生器
def col_name(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def excel_date(s):
    return (date.fromisoformat(s) - date(1899, 12, 30)).days


def sheet_xml(rows, widths, freeze=True, autofilter=True):
    """rows：由 (value, style) 組成的二維串列；value 為 None 代表空白儲存格。"""
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">']
    if freeze:
        out.append('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" '
                   'activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>')
    out.append("<cols>" + "".join(
        f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths)) + "</cols>")
    out.append("<sheetData>")
    for r, row in enumerate(rows, 1):
        cells = []
        for c, cell in enumerate(row):
            v, st = cell if isinstance(cell, tuple) else (cell, 0)
            if v is None or v == "":
                continue
            ref = f"{col_name(c)}{r}"
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                cells.append(f'<c r="{ref}" s="{st}"><v>{v}</v></c>')
            else:
                cells.append(f'<c r="{ref}" s="{st}" t="inlineStr"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>')
        out.append(f'<row r="{r}">' + "".join(cells) + "</row>")
    out.append("</sheetData>")
    if autofilter and rows:
        out.append(f'<autoFilter ref="A1:{col_name(len(rows[0]) - 1)}{len(rows)}"/>')
    out.append("</worksheet>")
    return "".join(out)


STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="4">
<numFmt numFmtId="164" formatCode="yyyy/mm/dd"/>
<numFmt numFmtId="165" formatCode="#,##0"/>
<numFmt numFmtId="166" formatCode="#,##0.0"/>
<numFmt numFmtId="167" formatCode="0.0%"/>
</numFmts>
<fonts count="3">
<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="14"/><name val="Calibri"/><family val="2"/></font>
</fonts>
<fills count="3">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="8">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment wrapText="1" vertical="center" horizontal="center"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="167" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""


def write_xlsx(path, sheets):
    n = len(sheets)
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
          + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
                    'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                    for i in range(1, n + 1)) + "</Types>")
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>')
    wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
          + "".join(f'<sheet name="{escape(nm)}" sheetId="{i}" r:id="rId{i}"/>' for i, (nm, _) in enumerate(sheets, 1))
          + "</sheets></workbook>")
    wbrels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
              + "".join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
                        for i in range(1, n + 1))
              + f'<Relationship Id="rId{n+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
              '</Relationships>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("xl/workbook.xml", wb)
        z.writestr("xl/_rels/workbook.xml.rels", wbrels)
        z.writestr("xl/styles.xml", STYLES)
        for i, (_, xml) in enumerate(sheets, 1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", xml)


# ---------------------------------------------------------------- 資料讀取與彙整
def read_csv(name):
    p = os.path.join(DATA, name)
    if not os.path.exists(p):
        return []
    with open(p, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def num(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return None


def rng(rs):
    ds = sorted({r["ngay"] for r in rs if r.get("ngay")})
    return f"{date.fromisoformat(ds[0]):%Y/%m/%d} – {date.fromisoformat(ds[-1]):%Y/%m/%d}（{len(ds)} 天）" if ds else "尚無資料"


def build():
    pt = read_csv("phu_tai.csv")
    cc = read_csv("co_cau_nguon.csv")
    nltt = read_csv("nltt_daily.csv")
    mtmn = read_csv("mtmn_30m.csv")
    fc = read_csv("htd_forecast_30m.csv")
    pr = read_csv("ttd_price_30m.csv")
    cap = read_csv("capacity_daily.csv")
    htd_act = read_csv("htd_dispatch_daily.csv")
    htd_ops = read_csv("htd_ops_daily.csv")

    pt_day = defaultdict(list)
    for r in pt:
        pt_day[r["ngay"]].append(r)
    cc_day = defaultdict(list)
    for r in cc:
        cc_day[r["ngay"]].append(r)

    # ---- 每日彙總
    daily = []
    for d in sorted(set(pt_day) | set(cc_day)):
        o = {"ngay": d}
        rs = pt_day.get(d, [])
        ps = [(num(r["quoc_gia_MW"]), r["gio"]) for r in rs if num(r["quoc_gia_MW"])]
        if ps:
            mx, mn = max(ps), min(ps)
            s = sum(p for p, _ in ps)
            o.update(pmax=mx[0], gmax=mx[1], pmin=mn[0], gmin=mn[1], ptb=s / len(ps), a=s * 0.5 / 1000)
            for k in ("bac_MW", "trung_MW", "nam_MW"):
                vs = [num(r[k]) for r in rs if num(r[k]) is not None]
                o[k] = max(vs) if vs else None
        rs = cc_day.get(d, [])
        if rs:
            tot = 0.0
            for k in NGUON:
                g = sum(max(0.0, num(r.get(k)) or 0.0) for r in rs) * 0.5 / 1000
                o["g_" + k] = g
                tot += g
            o["g_tot"] = tot
            o["nltt"] = sum(o["g_" + k] for k in NLTT) / tot if tot else None
        daily.append(o)

    hdr = ["日期", "星期", "Pmax (MW)", "Pmax 時間", "Pmin (MW)", "Pmin 時間", "Ptb (MW)", "日用電量 A (GWh)",
           "Ptb/Pmax", "Pmin/Pmax", "北部 Pmax (MW)", "中部 Pmax (MW)", "南部 Pmax (MW)"] + \
          [f"{v} (GWh)" for v in NGUON.values()] + ["總發電量 (GWh)", "再生能源占比"]
    rows = [[(h, S_HDR) for h in hdr]]
    for o in daily:
        dd = date.fromisoformat(o["ngay"])
        has = "pmax" in o
        row = [(excel_date(o["ngay"]), S_DATE), (THU[dd.weekday()], S_TXT),
               (o.get("pmax"), S_INT), (o.get("gmax"), S_TXT), (o.get("pmin"), S_INT), (o.get("gmin"), S_TXT),
               (o.get("ptb"), S_INT), (o.get("a"), S_DEC),
               (o["ptb"] / o["pmax"] if has else None, S_PCT), (o["pmin"] / o["pmax"] if has else None, S_PCT),
               (o.get("bac_MW"), S_INT), (o.get("trung_MW"), S_INT), (o.get("nam_MW"), S_INT)]
        row += [(o.get("g_" + k), S_DEC) for k in NGUON]
        row += [(o.get("g_tot"), S_DEC), (o.get("nltt"), S_PCT)]
        rows.append(row)
    sh_day = sheet_xml(rows, [12, 6, 11, 9, 11, 9, 11, 12, 10, 10, 12, 12, 12] + [11] * len(NGUON) + [12, 11])

    # ---- 每月彙總
    months = OrderedDict()
    for o in daily:
        months.setdefault(o["ngay"][:7], []).append(o)
    hdr = ["月份", "天數", "Pmax (MW)", "Pmax 日期", "Pmax 時間", "Pmin (MW)", "Pmin 日期", "平均負載 Ptb (MW)",
           "月用電量 A (GWh)"] + [f"{v} (GWh)" for v in NGUON.values()] + ["總發電量 (GWh)", "再生能源占比"]
    rows = [[(h, S_HDR) for h in hdr]]
    for m, os_ in months.items():
        p = [o for o in os_ if "pmax" in o]
        c = [o for o in os_ if "g_tot" in o]
        mx = max(p, key=lambda o: o["pmax"]) if p else None
        mn = min(p, key=lambda o: o["pmin"]) if p else None
        row = [(f"{m[:4]}/{m[5:]}", S_TXT), (len(os_), S_INT),
               (mx["pmax"] if mx else None, S_INT), (excel_date(mx["ngay"]) if mx else None, S_DATE),
               (mx["gmax"] if mx else None, S_TXT),
               (mn["pmin"] if mn else None, S_INT), (excel_date(mn["ngay"]) if mn else None, S_DATE),
               (sum(o["ptb"] for o in p) / len(p) if p else None, S_INT),
               (sum(o["a"] for o in p) if p else None, S_DEC)]
        tot = sum(o["g_tot"] for o in c) if c else None
        row += [(sum(o["g_" + k] for o in c) if c else None, S_DEC) for k in NGUON]
        row += [(tot, S_DEC), ((sum(o["g_" + k] for o in c for k in NLTT) / tot) if tot else None, S_PCT)]
        rows.append(row)
    sh_month = sheet_xml(rows, [10, 8, 11, 12, 9, 11, 12, 11, 12] + [11] * len(NGUON) + [12, 11])

    # ---- 30 分鐘負載與發電結構
    hdr = ["日期", "時間", "全國 (MW)", "北部 (MW)", "中部 (MW)", "南部 (MW)"]
    rows = [[(h, S_HDR) for h in hdr]]
    for r in pt:
        rows.append([(excel_date(r["ngay"]), S_DATE), (r["gio"], S_TXT)] +
                    [(num(r[k]), S_DEC) for k in ("quoc_gia_MW", "bac_MW", "trung_MW", "nam_MW")])
    sh_pt = sheet_xml(rows, [12, 7, 14, 11, 11, 11])

    hdr = ["日期", "時間"] + [f"{v} (MW)" for v in NGUON.values()]
    rows = [[(h, S_HDR) for h in hdr]]
    for r in cc:
        rows.append([(excel_date(r["ngay"]), S_DATE), (r["gio"], S_TXT)] + [(num(r.get(k)), S_DEC) for k in NGUON])
    sh_cc = sheet_xml(rows, [12, 7] + [12] * len(NGUON))

    sheets = []
    extra_sheets = []

    # ---- 總裝置容量與預計調度
    if cap:
        hdr = ["日期", "電源類型", "總裝置容量 (MW)", "午間低谷預計調度 (MW)", "晚間尖峰預計調度 (MW)"]
        rows = [[(h, S_HDR) for h in hdr]]
        for r in cap:
            rows.append([
                (excel_date(r["ngay"]), S_DATE),
                (CAP_LABELS.get(r["loai"], r["loai"]), S_TXT),
                (num(r.get("installed_MW")), S_DEC),
                (num(r.get("midday_MW")), S_DEC),
                (num(r.get("evening_MW")), S_DEC),
            ])
        extra_sheets.append(("總裝置容量與調度", sheet_xml(rows, [12, 16, 18, 22, 22])))

    # ---- 再生能源每日
    if nltt:
        hdr = [
            "日期", "地面光電 (GWh)", "風力發電 (GWh)", "屋頂光電-商轉 (GWh)", "屋頂光電-發電端 (GWh)",
            "生質能 (GWh)", "地面光電 Pmax (MW)", "地面光電 P COD (MW)", "風電 Pmax (MW)",
            "風電 P COD (MW)", "生質能 Pmax (MW)", "生質能 P COD (MW)", "不含屋頂 Pmax (MW)",
            "不含屋頂 P COD (MW)", "不含屋頂總發電量 (MWh)", "含屋頂 Pmax (MW)",
        ]
        keys = [
            "solar_gwh", "wind_gwh", "rooftop_comm_gwh", "rooftop_gen_gwh", "biomass_gwh",
            "solar_max_MW", "solar_cod_MW", "wind_max_MW", "wind_cod_MW", "biomass_max_MW",
            "biomass_cod_MW", "total_max_MW", "total_cod_MW", "total_gen_mwh", "nltt_all_pmax_MW",
        ]
        rows = [[(h, S_HDR) for h in hdr]]
        for r in nltt:
            rows.append([(excel_date(r["ngay"]), S_DATE)] + [(num(r.get(k)), S_DEC) for k in keys])
        extra_sheets.append(("再生能源每日", sheet_xml(rows, [12] + [16] * len(keys))))

    # ---- 屋頂光電 30 分鐘
    if mtmn:
        hdr = ["日期", "時間"] + [f"{u} (MW)" for u in MTMN_UTILS]
        rows = [[(h, S_HDR) for h in hdr]]
        for r in mtmn:
            rows.append([(excel_date(r["ngay"]), S_DATE), (r["gio"], S_TXT)] + [(num(r.get(u)), S_DEC) for u in MTMN_UTILS])
        extra_sheets.append(("屋頂光電_30分鐘", sheet_xml(rows, [12, 7] + [14] * len(MTMN_UTILS))))

    # ---- HTĐ 預測負載 30 分鐘
    if fc:
        hdr = ["日期", "時間", "系統預測 (MW)", "北部預測 (MW)", "中部預測 (MW)", "南部預測 (MW)"]
        rows = [[(h, S_HDR) for h in hdr]]
        for r in fc:
            rows.append([(excel_date(r["ngay"]), S_DATE), (r["gio"], S_TXT)] +
                        [(num(r.get(k)), S_DEC) for k in ("ht_MW", "mb_MW", "mt_MW", "mn_MW")])
        extra_sheets.append(("預測負載_30分鐘", sheet_xml(rows, [12, 7, 14, 14, 14, 14])))

    # ---- TTĐ 邊際電價 30 分鐘
    if pr:
        hdr = ["日期", "時間", "系統 (đ/kWh)", "北部 (đ/kWh)", "中部 (đ/kWh)", "南部 (đ/kWh)"]
        rows = [[(h, S_HDR) for h in hdr]]
        for r in pr:
            rows.append([(excel_date(r["ngay"]), S_DATE), (r["gio"], S_TXT)] +
                        [(num(r.get(k)), S_DEC) for k in ("ht_vnd_kwh", "mb_vnd_kwh", "mt_vnd_kwh", "mn_vnd_kwh")])
        extra_sheets.append(("邊際電價_30分鐘", sheet_xml(rows, [12, 7, 14, 14, 14, 14])))

    # ---- HTĐ 實際尖離峰調度
    if htd_act:
        hdr = ["日期", "項目", "午間低谷 (MW)", "晚間尖峰 (MW)"]
        rows = [[(h, S_HDR) for h in hdr]]
        for r in htd_act:
            rows.append([
                (excel_date(r["ngay"]), S_DATE),
                (HTD_ACT_LABELS.get(r["loai"], r["loai"]), S_TXT),
                (num(r.get("midday_MW")), S_DEC),
                (num(r.get("evening_MW")), S_DEC),
            ])
        extra_sheets.append(("實際尖離峰調度", sheet_xml(rows, [12, 26, 16, 16])))

    # ---- HTĐ 日運轉參數摘要
    if htd_ops:
        ops_hdr = [
            "日期", "商轉最高出力 (MW)", "商轉最高時間", "商轉發電與進口 (GWh)",
            "發電端最高出力 (MW)", "發電端最高時間", "發電端發電與進口 (GWh)",
            "水力 (GWh)", "燃煤 (GWh)", "燃氣渦輪 (GWh)", "燃油 (GWh)",
            "風力 (GWh)", "地面光電 (GWh)", "屋頂光電-商轉 (GWh)",
            "屋頂光電-發電端 (GWh)", "進口電力 (GWh)", "其他 (GWh)",
        ]
        ops_cols = [
            ("comm_pmax_MW", S_DEC), ("comm_pmax_time", S_TXT), ("comm_energy_GWh", S_DEC),
            ("gen_pmax_MW", S_DEC), ("gen_pmax_time", S_TXT), ("gen_energy_GWh", S_DEC),
            ("hydro_GWh", S_DEC), ("coal_GWh", S_DEC), ("gas_do_GWh", S_DEC), ("oil_GWh", S_DEC),
            ("wind_GWh", S_DEC), ("solar_farm_GWh", S_DEC), ("rooftop_comm_GWh", S_DEC),
            ("rooftop_gen_GWh", S_DEC), ("import_GWh", S_DEC), ("other_GWh", S_DEC),
        ]
        rows = [[(h, S_HDR) for h in ops_hdr]]
        for r in htd_ops:
            row = [(excel_date(r["ngay"]), S_DATE)]
            for k, st in ops_cols:
                row.append((r.get(k) or "", S_TXT) if st == S_TXT else (num(r.get(k)), st))
            rows.append(row)
        extra_sheets.append(("日運轉參數摘要", sheet_xml(rows, [12] + [16] * len(ops_cols))))

    # ---- 說明頁
    now = datetime.now(VN_TZ).strftime("%Y/%m/%d %H:%M")
    sheet_names = ["使用說明", "每日彙總", "每月彙總", "30分鐘負載", "30分鐘發電結構"] + [nm for nm, _ in extra_sheets]
    info = [
        [("越南國家電力系統運轉資料 – NSMO", S_TITLE)],
        [],
        [("資料來源", S_TXT), ("https://www.nsmo.vn/dashboard/tonghop", S_TXT)],
        [("更新時間（越南 UTC+7）", S_TXT), (now, S_TXT)],
        [("30 分鐘負載資料", S_TXT), (rng(pt), S_TXT)],
        [("30 分鐘發電結構資料", S_TXT), (rng(cc), S_TXT)],
        [("總裝置容量與調度", S_TXT), (rng(cap), S_TXT)],
        [("再生能源每日資料", S_TXT), (rng(nltt), S_TXT)],
        [("屋頂光電 30 分鐘", S_TXT), (rng(mtmn), S_TXT)],
        [("預測負載 30 分鐘", S_TXT), (rng(fc), S_TXT)],
        [("邊際電價 30 分鐘", S_TXT), (rng(pr), S_TXT)],
        [("實際尖離峰調度", S_TXT), (rng(htd_act), S_TXT)],
        [("日運轉參數摘要", S_TXT), (rng(htd_ops), S_TXT)],
        [("網頁儀表板", S_TXT), ("https://mrsuspence.github.io/vietnam-power-load/", S_TXT)],
        [],
        [("說明與工作表對應", S_TXT)],
        [("", 0), ("工作表：" + "、".join(sheet_names) + "。", S_TXT)],
        [("", 0), ("本檔案每日會自動覆寫（越南時間約 06:17、09:17、12:47、18:17／台灣時間約 07:17、10:17、13:47、19:17）。請勿直接修改此檔案；若需製作報表，請另建檔案並以連結／Power Query 引用本檔。", S_TXT)],
        [("", 0), ("時間欄位為 30 分鐘區間的結束時刻；24:00 代表當天最後一個區間（23:30–24:00）。", S_TXT)],
        [("", 0), ("Ptb 為 48 個區間平均值；A = ΣP × 0.5 h；各電源發電量由 30 分鐘出力積分計算（地面型光電夜間負值以 0 計）。", S_TXT)],
        [("", 0), ("再生能源 = 生質能 + 風力發電 + 地面型光電 + 屋頂型光電；P COD 為商轉裝置容量（不含屋頂光電）。", S_TXT)],
        [("", 0), ("註：NSMO 網頁端 BCSX 圓餅圖顯示單位誤標為 tr.kWh，經比對 API 實際回傳數值為當日 MWh（1,000 MWh = 1 GWh）。", S_TXT)],
        [("", 0), ("分區資料與全國資料來自 NSMO 兩個不同報表／序列，因此北、中、南三區加總與全國總值可能存在微小誤差。", S_TXT)],
    ]
    sh_info = sheet_xml(info, [22, 115], freeze=False, autofilter=False)

    sheets = [("使用說明", sh_info), ("每日彙總", sh_day), ("每月彙總", sh_month),
              ("30分鐘負載", sh_pt), ("30分鐘發電結構", sh_cc)] + extra_sheets
    return sheets


def write_translated_csv(src_name, dst_path, col_map, value_transforms=None):
    """讀取 docs/data 內的原始 CSV，轉成中文表頭（UTF-8 with BOM）寫到暫存檔後再覆寫至目的路徑。"""
    rows = read_csv(src_name)
    if not rows:
        return True
    value_transforms = value_transforms or {}
    tmp = os.path.join(tempfile.gettempdir(), os.path.basename(dst_path))
    with open(tmp, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow([label for _, label in col_map])
        for r in rows:
            out_row = []
            for k, _ in col_map:
                v = r.get(k, "")
                if k in value_transforms:
                    v = value_transforms[k](v)
                out_row.append(v)
            w.writerow(out_row)
    return place(tmp, dst_path)


def place(src, dst, tries=6, wait=20):
    """複製 src -> dst；若 dst 被鎖定（例如有人開啟中）則重試。"""
    for i in range(tries):
        try:
            shutil.copyfile(src, dst + ".tmp")
            os.replace(dst + ".tmp", dst)
            return True
        except PermissionError:
            print(f"  {os.path.basename(dst)} 目前被鎖定（是否有人開啟中？），{wait} 秒後重試…", flush=True)
            try:
                os.remove(dst + ".tmp")
            except OSError:
                pass
            time.sleep(wait)
    return False


def main():
    if not OUT_DIR:
        print("未設定 EXCEL_DIR，略過匯出 Excel。")
        return
    if not os.path.isdir(OUT_DIR):
        print(f"找不到資料夾：{OUT_DIR}")
        sys.exit(1)
    sheets = build()
    tmp = os.path.join(tempfile.gettempdir(), OUT_NAME)
    write_xlsx(tmp, sheets)
    ok = place(tmp, os.path.join(OUT_DIR, OUT_NAME))

    exports = [
        ("phu_tai.csv", "NSMO_30分鐘負載.csv", [
            ("ngay", "日期"), ("gio", "時間"), ("quoc_gia_MW", "全國 (MW)"),
            ("bac_MW", "北部 (MW)"), ("trung_MW", "中部 (MW)"), ("nam_MW", "南部 (MW)"),
        ], None),
        ("co_cau_nguon.csv", "NSMO_30分鐘發電結構.csv",
         [("ngay", "日期"), ("gio", "時間")] + [(k, f"{v} (MW)") for k, v in NGUON.items()], None),
        ("capacity_daily.csv", "NSMO_總裝置容量與調度.csv", [
            ("ngay", "日期"), ("loai", "電源類型"), ("installed_MW", "總裝置容量 (MW)"),
            ("midday_MW", "午間低谷預計調度 (MW)"), ("evening_MW", "晚間尖峰預計調度 (MW)"),
        ], {"loai": lambda v: CAP_LABELS.get(v, v)}),
        ("nltt_daily.csv", "NSMO_再生能源每日.csv", [
            ("ngay", "日期"), ("solar_gwh", "地面光電 (GWh)"), ("wind_gwh", "風力發電 (GWh)"),
            ("rooftop_comm_gwh", "屋頂光電-商轉 (GWh)"), ("rooftop_gen_gwh", "屋頂光電-發電端 (GWh)"),
            ("biomass_gwh", "生質能 (GWh)"), ("solar_max_MW", "地面光電 Pmax (MW)"),
            ("solar_cod_MW", "地面光電 P COD (MW)"), ("wind_max_MW", "風電 Pmax (MW)"),
            ("wind_cod_MW", "風電 P COD (MW)"), ("biomass_max_MW", "生質能 Pmax (MW)"),
            ("biomass_cod_MW", "生質能 P COD (MW)"), ("total_max_MW", "不含屋頂 Pmax (MW)"),
            ("total_cod_MW", "不含屋頂 P COD (MW)"), ("total_gen_mwh", "不含屋頂總發電量 (MWh)"),
            ("nltt_all_pmax_MW", "含屋頂 Pmax (MW)"),
        ], None),
        ("mtmn_30m.csv", "NSMO_屋頂光電_30分鐘.csv",
         [("ngay", "日期"), ("gio", "時間")] + [(u, f"{u} (MW)") for u in MTMN_UTILS], None),
        ("htd_forecast_30m.csv", "NSMO_預測負載_30分鐘.csv", [
            ("ngay", "日期"), ("gio", "時間"), ("ht_MW", "系統預測 (MW)"),
            ("mb_MW", "北部預測 (MW)"), ("mt_MW", "中部預測 (MW)"), ("mn_MW", "南部預測 (MW)"),
        ], None),
        ("ttd_price_30m.csv", "NSMO_邊際電價_30分鐘.csv", [
            ("ngay", "日期"), ("gio", "時間"), ("ht_vnd_kwh", "系統 (đ/kWh)"),
            ("mb_vnd_kwh", "北部 (đ/kWh)"), ("mt_vnd_kwh", "中部 (đ/kWh)"), ("mn_vnd_kwh", "南部 (đ/kWh)"),
        ], None),
        ("htd_dispatch_daily.csv", "NSMO_實際尖離峰調度.csv", [
            ("ngay", "日期"), ("loai", "項目"), ("midday_MW", "午間低谷 (MW)"), ("evening_MW", "晚間尖峰 (MW)"),
        ], {"loai": lambda v: HTD_ACT_LABELS.get(v, v)}),
        ("htd_ops_daily.csv", "NSMO_日運轉參數摘要.csv", [
            ("ngay", "日期"), ("comm_pmax_MW", "商轉最高出力 (MW)"), ("comm_pmax_time", "商轉最高時間"),
            ("comm_energy_GWh", "商轉發電與進口 (GWh)"), ("gen_pmax_MW", "發電端最高出力 (MW)"),
            ("gen_pmax_time", "發電端最高時間"), ("gen_energy_GWh", "發電端發電與進口 (GWh)"),
            ("hydro_GWh", "水力 (GWh)"), ("coal_GWh", "燃煤 (GWh)"), ("gas_do_GWh", "燃氣渦輪 (GWh)"),
            ("oil_GWh", "燃油 (GWh)"), ("wind_GWh", "風力 (GWh)"), ("solar_farm_GWh", "地面光電 (GWh)"),
            ("rooftop_comm_GWh", "屋頂光電-商轉 (GWh)"), ("rooftop_gen_GWh", "屋頂光電-發電端 (GWh)"),
            ("import_GWh", "進口電力 (GWh)"), ("other_GWh", "其他 (GWh)"),
        ], None),
    ]
    for src, dst_name, cmap, transforms in exports:
        ok = write_translated_csv(src, os.path.join(OUT_DIR, dst_name), cmap, transforms) and ok

    print(("已寫入" if ok else "寫入失敗（檔案可能正被開啟）") + f"：{OUT_DIR}")
    if not ok:
        sys.exit(1)


if __name__ == "__main__":
    main()
