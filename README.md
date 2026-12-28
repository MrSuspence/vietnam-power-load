# 越南國家電力系統負載圖表

這是一個靜態網頁儀表板，用來顯示越南國家電力系統（HTĐ）的負載曲線（30 分鐘一筆，包含全國與北、中、南三個區域）及各類電源發電結構。資料擷取自越南國家電力系統與電力市場調度營運公司（[NSMO](https://www.nsmo.vn/dashboard/tonghop)），並透過 GitHub Actions 每日自動更新後部署至 GitHub Pages。

## 專案結構

```
.github/workflows/update.yml   每日 09:17 與 12:47（越南時間 UTC+7）排程：抓取資料 → commit → 部署網頁
scripts/fetch_nsmo.py          抓取 NSMO 資料，自動補齊自 2026-01-01 起缺少的日期，僅使用 Python 標準函式庫
scripts/export_excel.py        將 CSV 資料匯出為全中文 Excel（NSMO_越南電力系統運轉資料.xlsx）與中文表頭 CSV 到 EXCEL_DIR
docs/index.html                靜態儀表板網頁（使用 D3.js v7）
docs/data/phu_tai.csv          負載資料欄位：ngay, gio, quoc_gia_MW, bac_MW, trung_MW, nam_MW
                               全國與分區負載皆取自 BCSX 生產報告（GetBcsxChartDataPhuTai 的
                               "Quốc gia"、"Bắc"、"Trung"、"Nam" 四條曲線）
docs/data/co_cau_nguon.csv     依電源類型區分的發電出力（取自 BCSX）；若 NSMO 新增尚未建欄的類型，會累加至 khac_chua_phan_loai
docs/data/meta.json            更新時間、各檔案資料筆數與起迄日期
```

> 註：為保持與既有資料管線、自動化排程相容，儲存庫內的原始 `docs/data/*.csv` 欄位名稱、`meta.json` 欄位鍵值、網址查詢參數（`?ngay=`）以及呼叫 NSMO API 時比對用的越南文系列名稱皆維持原名；但透過 `export_excel.py` 輸出至 `EXCEL_DIR` 的 Excel 檔名、工作表名稱、以及兩份 CSV 副本（檔名與欄位表頭，採 UTF-8 BOM 編碼）皆已改為繁體中文。

## 常見縮寫說明

- **NSMO**：Công ty TNHH MTV Vận hành hệ thống điện và thị trường điện Quốc gia（越南國家電力系統與電力市場調度營運公司）
- **HTĐ**（Hệ thống điện）：電力系統
- **TTĐ**（Thị trường điện）：電力市場
- **BCSX**（Báo cáo sản xuất）：生產報告
- **NLTT**（Năng lượng tái tạo）：再生能源
- **ĐMT / ĐMTMN**：太陽光電／屋頂型太陽光電（Điện mặt trời / Điện mặt trời mái nhà）

## 部署至 GitHub Pages（只需設定一次，約 10 分鐘）

1. 登入 GitHub，點選 **New repository**，輸入名稱（例如 `phu-tai-htd`），選擇 **Public**，按下 **Create repository**。
2. 在新建的儲存庫中點選 **uploading an existing file**，拖曳並上傳本資料夾內的**全部內容**（含 `.github` 資料夾），按下 **Commit changes**。
   - 請確認儲存庫內有 `.github/workflows/update.yml`（Windows 有時會略過以 `.` 開頭的資料夾）。若缺少，請點選 **Add file → Create new file**，輸入檔名 `.github/workflows/update.yml` 並貼上檔案內容。
3. 前往 **Settings → Pages → Build and deployment → Source**：選擇 **GitHub Actions**。
4. 前往 **Settings → Actions → General → Workflow permissions**：選擇 **Read and write permissions**，按下 **Save**。
5. 進入 **Actions** 分頁，選擇 **更新 NSMO 負載資料**，按下 **Run workflow**。首次執行會從 `2026-01-01` 開始補齊資料，約需 5–10 分鐘。
6. 執行完成後，網頁網址為 `https://<帳號名稱>.github.io/<儲存庫名稱>/`（也會顯示在執行紀錄的 **deploy** 步驟中）。

設定完成後，workflow 會每日自動執行。`12:47` 的排程用於補抓：若上午 NSMO 尚未公布前一天的完整資料，中午會再嘗試一次。

## 使用方式

- 切換日期：使用日期選擇器、前後按鈕 `‹ ›`、點擊 `Pmax – Pmin` 趨勢圖，或點擊「每日彙總」表格中的任一列。
- 直接開啟指定日期：`.../?ngay=2026-10-21`。
- 下載原始 CSV 資料：`.../data/phu_tai.csv`、`.../data/co_cau_nguon.csv`。

## 當 workflow 執行失敗時

GitHub 會在執行失敗時寄送通知信，常見原因如下：

- **NSMO 封鎖海外伺服器連線**（GitHub Actions 託管機器位於美國／歐洲）。解決方式：改在越南可連線的電腦上執行腳本後推送資料：
  ```
  python scripts/fetch_nsmo.py
  ```
  接著將更新後的 `docs/data/` 上傳回儲存庫（或執行 `git push`）。若此限制長期存在，建議在越南境內的電腦安裝 **self-hosted runner**（Settings → Actions → Runners），並在 `.github/workflows/update.yml` 中使用 `runs-on: self-hosted`（目前本專案的 `fetch` 工作已設定為 `self-hosted`）。
- **NSMO 變更網站結構或 API 端點。** 本腳本目前呼叫綜合儀表板背後的兩個內部端點（並非公開 API）：
  - `/Dashboard/GetBcsxChartDataPhuTai?ngay=dd/mm/yyyy`：全國與分區負載（BCSX）
  - `/Dashboard/GetBcsxChartDataCongSuatTheoLoaiHinh?ngay=dd/mm/yyyy`：依電源類型之發電結構（BCSX）

  若端點路徑或回傳格式異動，需同步修改 `scripts/fetch_nsmo.py`。

## 資料說明

- **時間欄位（`gio`）**：代表該 30 分鐘區間的結束時刻；`24:00` 為當天最後一個區間（23:30–24:00）。
- **計算指標**：`Ptb` 為 48 個區間的平均值；日用電量 `A = ΣP × 0.5 h`（GWh）。以上為依圖表數據重新計算的數值，並非 NSMO 官方正式公布的結算數字。
- **區域加總誤差**：分區資料與全國資料可能來自不同的統計序列，因此北、中、南三區加總與全國總值之間可能會有微小差異。
- **補抓更早歷史資料**（API 至少保有 2025 年起的資料）：可執行 `python scripts/fetch_nsmo.py --from 2025-01-01`，或調整環境變數 `NSMO_START`。
- **對外公開使用**：請務必註明資料來源為 NSMO；儀表板頁尾已內建來源標註。
