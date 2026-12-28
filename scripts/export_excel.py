#!/usr/bin/env python3
"""
將 NSMO 資料（docs/data/*.csv）匯出為一份全中文 Excel 檔案，並一併匯出兩份中文檔名與中文表頭的 CSV
（UTF-8 with BOM，Excel 直接開啟不會亂碼）到 EXCEL_DIR 資料夾。僅使用 Python 標準函式庫（>= 3.8），
不需安裝 openpyxl。

    set EXCEL_DIR=D:\\OneDrive\\...\\NSMO_Export
    python scripts/export_excel.py

工作表：使用說明、每日彙總、每月彙總、30分鐘負載、30分鐘發電結構。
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
CSV_PT_NAME = os.environ.get("CSV_PT_NAME", "NSMO_30分鐘負載.csv")
CSV_CC_NAME = os.environ.get("CSV_CC_NAME", "NSMO_30分鐘發電結構.csv")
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
    """sheets：(工作表名稱, xml) 串列。"""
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
          + "</sheets>"
          + "".join(f'<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="{i}" hidden="1"/></definedNames>'
                    for i in [])
          + "</workbook>")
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


def build():
    pt = read_csv("phu_tai.csv")
    cc = read_csv("co_cau_nguon.csv")
    try:
        with open(os.path.join(DATA, "meta.json"), encoding="utf-8") as f:
            meta = json.load(f)
    except Exception:
        meta = {}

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
        row += [(tot, S_DEC),
                ((sum(o["g_" + k] for o in c for k in NLTT) / tot) if tot else None, S_PCT)]
        rows.append(row)
    sh_month = sheet_xml(rows, [10, 8, 11, 12, 9, 11, 12, 11, 12] + [11] * len(NGUON) + [12, 11])

    # ---- 30 分鐘原始資料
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

    # ---- 說明頁
    now = datetime.now(VN_TZ).strftime("%Y/%m/%d %H:%M")
    def rng(rs):
        ds = sorted({r["ngay"] for r in rs})
        return f"{date.fromisoformat(ds[0]):%Y/%m/%d} – {date.fromisoformat(ds[-1]):%Y/%m/%d}（{len(ds)} 天）" if ds else "尚無資料"
    info = [
        [("越南國家電力系統運轉資料 – NSMO", S_TITLE)],
        [],
        [("資料來源", S_TXT), ("https://www.nsmo.vn/dashboard/tonghop", S_TXT)],
        [("更新時間（越南 UTC+7）", S_TXT), (now, S_TXT)],
        [("30 分鐘負載資料", S_TXT), (rng(pt), S_TXT)],
        [("30 分鐘發電結構資料", S_TXT), (rng(cc), S_TXT)],
        [("網頁儀表板", S_TXT), ("https://mrsuspence.github.io/vietnam-power-load/", S_TXT)],
        [],
        [("說明與工作表對應", S_TXT)],
        [("", 0), ("工作表：使用說明、每日彙總、每月彙總、30分鐘負載、30分鐘發電結構。", S_TXT)],
        [("", 0), ("本檔案每日會自動覆寫（越南時間約 09:17、12:47／台灣時間約 10:17、13:47）。請勿直接修改此檔案或新增工作表；若需製作報表，請另建檔案並以連結／Power Query 引用本檔。", S_TXT)],
        [("", 0), ("時間欄位為 30 分鐘區間的結束時刻；24:00 代表當天最後一個區間（23:30–24:00）。", S_TXT)],
        [("", 0), ("Ptb 為 48 個區間平均值；A = ΣP × 0.5 h；各電源發電量由 30 分鐘出力積分計算（地面型光電夜間負值以 0 計）。", S_TXT)],
        [("", 0), ("再生能源 = 生質能 + 風力發電 + 地面型光電 + 屋頂型光電。", S_TXT)],
        [("", 0), ("分區資料與全國資料來自 NSMO 兩個不同報表／序列，因此北、中、南三區加總與全國總值可能存在微小誤差。", S_TXT)],
    ]
    sh_info = sheet_xml(info, [22, 110], freeze=False, autofilter=False)

    return [("使用說明", sh_info), ("每日彙總", sh_day), ("每月彙總", sh_month),
            ("30分鐘負載", sh_pt), ("30分鐘發電結構", sh_cc)]


def write_translated_csv(src_name, dst_path, col_map):
    """讀取 docs/data 內的原始 CSV，轉成中文表頭（UTF-8 with BOM）寫到暫存檔後再覆寫至目的路徑。"""
    rows = read_csv(src_name)
    if not rows:
        return True
    tmp = os.path.join(tempfile.gettempdir(), os.path.basename(dst_path))
    with open(tmp, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow([label for _, label in col_map])
        for r in rows:
            w.writerow([r.get(k, "") for k, _ in col_map])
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
    pt_map = [
        ("ngay", "日期"), ("gio", "時間"), ("quoc_gia_MW", "全國 (MW)"),
        ("bac_MW", "北部 (MW)"), ("trung_MW", "中部 (MW)"), ("nam_MW", "南部 (MW)"),
    ]
    cc_map = [("ngay", "日期"), ("gio", "時間")] + [(k, f"{v} (MW)") for k, v in NGUON.items()]
    ok = write_translated_csv("phu_tai.csv", os.path.join(OUT_DIR, CSV_PT_NAME), pt_map) and ok
    ok = write_translated_csv("co_cau_nguon.csv", os.path.join(OUT_DIR, CSV_CC_NAME), cc_map) and ok
    print(("已寫入" if ok else "寫入失敗（檔案可能正被開啟）") + f"：{OUT_DIR}")
    if not ok:
        sys.exit(1)


if __name__ == "__main__":
    main()
