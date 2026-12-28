# 越南國家電力系統綜合儀表板

這是一個靜態網頁儀表板（GitHub Pages），整合越南國家電力系統與電力市場調度營運公司（[NSMO](https://www.nsmo.vn/dashboard/tonghop)）綜合儀表板的全部 **15 個後端端點**，涵蓋實際負載、發電結構、再生能源（含五大配電公司屋頂型光電）、總裝置容量與尖離峰調度、預測負載及區域邊際電價。

## 專案結構

```
.github/workflows/update.yml   每日 4 次排程（越南時間 06:17、09:17、12:47、18:17；UTC+7）：
                               抓取資料 → commit & push → 匯出 Excel/CSV → 部署 GitHub Pages
scripts/fetch_nsmo.py          抓取 BCSX 30 分鐘負載與 12 類電源發電結構（僅用 Python 標準函式庫）
scripts/fetch_nsmo_extra.py    抓取其餘 13 個端點（NLTT、HTĐ、TTĐ、總裝置容量、BCSX 分布統計）
scripts/export_excel.py        匯出全中文 Excel（NSMO_越南電力系統運轉資料.xlsx）與中文表頭 CSV 至 EXCEL_DIR
docs/index.html                4 分頁靜態儀表板網頁（D3.js v7）
docs/data/phu_tai.csv          BCSX 30 分鐘全國與分區負載（MW）
docs/data/co_cau_nguon.csv     BCSX 30 分鐘發電結構（12 類電源，MW）
docs/data/nltt_daily.csv       每日再生能源發電量（GWh）、P max（MW）、商轉裝置容量 P COD（MW）
docs/data/mtmn_30m.csv         五大配電公司屋頂型光電 30 分鐘出力（MW）
docs/data/htd_forecast_30m.csv HTĐ 30 分鐘預測負載（MW）
docs/data/ttd_price_30m.csv    TTĐ 30 分鐘系統與分區邊際電價（đ/kWh）
docs/data/capacity_daily.csv     每日總裝置容量與午間低谷／晚間尖峰預計調度出力（MW）
docs/data/htd_dispatch_daily.csv 每日實際午間低谷／晚間尖峰調度出力（MW，HTDCongSuatHD）
docs/data/htd_ops_daily.csv      每日運轉參數摘要（商轉／發電端 Pmax 與各電源 GWh，HTDThongSoVH）
docs/data/latest_snapshot.json   最新快照（電源／業主日發電占比 MWh、電廠座數、電源結構快照、HTD/TTD 最新表）
docs/data/meta.json            基礎資料更新時間與起迄日期
docs/data/meta_extra.json      擴充資料更新時間與起迄日期
```

> 註：儲存庫內部的 `docs/data/` CSV 與 JSON 保留既有鍵值以維持管線相容；透過 `export_excel.py` 匯出至 `EXCEL_DIR` 的 Excel 檔名、工作表名稱與 CSV 副本（檔名與欄位表頭，UTF-8 with BOM）皆為繁體中文。

## 四大儀表板分頁

1. **負載與發電（BCSX）**：全國／分區 30 分鐘負載曲線、`Pmax–Pmin` 趨勢、逐時發電結構、每日各電源發電量、月／日彙總，以及當日電源類型／業主類型發電量占比（MWh）。
2. **再生能源（NLTT）**：四大再生能源 KPI、每日運轉表（`P max`、`P COD`、發電量與估算容量因數）、每日／區間趨勢圖（含屋頂光電 `P max` 折線）、電廠座數分布，以及五大配電公司（`EVNHCMC`、`EVNHANOI`、`EVNCPC`、`EVNSPC`、`EVNNPC`）屋頂型光電 30 分鐘曲線。
3. **電力系統與裝置容量（HTĐ）**：總裝置容量與午間低谷／晚間尖峰預計調度表（`TTDCongSuatHD`，支援切換歷史日期）、實際尖離峰調度對照表（`HTDCongSuatHD`）、系統電源結構快照（`GetChartNguonDien`，不含屋頂光電）、運轉參數摘要（`HTDThongSoVH`），以及預測負載 vs 實際負載 30 分鐘對照曲線。
4. **電力市場（TTĐ）**：系統與北／中／南 30 分鐘邊際電價曲線（`đ/kWh`）、價差 KPI、每日均價／高價／低價趨勢與預計尖離峰調度參考表。

## 常見縮寫與資料口徑提醒

- **NSMO**：Công ty TNHH MTV Vận hành hệ thống điện và thị trường điện Quốc gia（越南國家電力系統與電力市場調度營運公司）
- **HTĐ**（Hệ thống điện）：電力系統
- **TTĐ**（Thị trường điện）：電力市場
- **BCSX**（Báo cáo sản xuất）：生產報告
- **NLTT**（Năng lượng tái tạo）：再生能源
- **ĐMT / ĐMTMN**：太陽光電／屋頂型太陽光電
- **P COD**：已商轉裝置容量（MW；NLTT 日表不含屋頂型光電）
- **單位勘誤**：NSMO 原始網頁將 BCSX 兩張發電占比圓餅圖（依類型／依業主）標示為 `tr.kWh`，經比對 API 實際回傳值為**當日 MWh**（`1,000 MWh = 1 GWh`），本儀表板已更正為 `MWh`。
- **日期偏移防呆**：NSMO 後端 `/HTDCongSuatHD` 與 `/HTDThongSoVH` 回傳的實際為 `D-1` 報表；`/TTDCongSuatHD` 在歷史日期查詢上曾出現偏移 1 天現象，故 `fetch_nsmo_extra.py` 會直接解析 HTML 標題內的日期儲存。

## 使用與手動執行

- 網址查詢參數：支援 `?tab=bcsx|nltt|htd|ttd` 與 `?ngay=YYYY-MM-DD`。
- 本機或越南 runner 手動補抓（所有歷史資料集皆會跟隨 `--from` / `NSMO_START`，對應 workflow 的 `tu_ngay` 輸入）：
  ```
  python scripts/fetch_nsmo.py
  python scripts/fetch_nsmo_extra.py --from 2026-01-01
  python scripts/export_excel.py
  ```
- 若 GitHub Actions 出現 NSMO 無法連線，請確認位於越南境內的 Windows `self-hosted` runner 正常上線且可存取 `https://www.nsmo.vn`。
- 公開引用請標明資料來源為 NSMO；網頁頁尾已附來源標註。
