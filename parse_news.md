# 聯合報新聞資料解析器 (United Daily News Parser)

這是一個專門用來解析「台北大學 NTPU 聯合報」歷史新聞資料集（1990-2024）的 Python 腳本。
程式使用「區塊導向 (Block-based)」的邏輯，能夠精準處理跨行的長篇新聞正文，並解決舊有資料的編碼（亂碼）問題。

## 系統需求
- Python 3.8+
- 必需套件：`pandas`, `openpyxl`

安裝套件：
```bash
pip install pandas openpyxl
```

---

## 快速開始

將 `parse_news.py` 放在包含所有 `UN_NTPU_YYYY-MM` 資料夾的同一層目錄下，然後打開終端機 (命令提示字元或 PowerShell) 執行：

### 1. 解析全部資料 (最常用)
```bash
python parse_news.py --all
```
> **說明**：自動掃描當前目錄下所有的 `UN_NTPU_YYYY-MM` 資料夾並進行解析，最後會產出一份名為 `NTPU_News_Analysis_9999months.xlsx` 的 Excel 綜合分析報表。


### 2. 小範圍測試 (例如先測 3 個月)
```bash
python parse_news.py --months 3
```
> **說明**：為了避免等待時間過長，可以先處理前 3 個資料夾確認運作正常。產出的報表將命名為 `NTPU_News_Analysis_3months.xlsx`。

---

## 進階匯出選項

除了預設會產生的 Excel **統計報表**外，您可以透過 `--export` 參數將**所有完整的新聞內容（包含成千上萬字的正文）**匯出成您需要的資料庫或檔案格式，方便後續做文字探勘或大數據分析：

### 匯出為 SQLite 資料庫 (推薦)
```bash
python parse_news.py --all --export sqlite
```
會產生一個 `full_export_9999months.db`，裡面有一張 `articles` 資料表，包含所有欄位與新聞正文。

### 匯出為 CSV 檔案
```bash
python parse_news.py --all --export csv
```
會產生一個 `full_export_9999months.csv`（使用 UTF-8-SIG 編碼，Excel 開啟不亂碼）。

### 匯出為 JSONL (JSON Lines) 檔案
```bash
python parse_news.py --all --export jsonl
```
會產生一個 `full_export_9999months.jsonl`，每一行都是一個完整的 JSON 物件，非常適合用來串接機器學習或大語言模型訓練。

---

## 參數列表總覽

| 參數 | 預設值 | 說明 |
| :--- | :--- | :--- |
| `--base-dir` | `.` (當前目錄) | 指定包含新聞資料夾的「根目錄」路徑。 |
| `--months` | `9999` (全範圍) | 指定要處理前 N 個月份的資料夾（測試用）。 |
| `--all` | `False` | 加上此旗標表示「我要處理所有的資料夾」。 |
| `--export` | 無 | 選擇額外匯出完整新聞資料的格式，可填：`csv`, `jsonl`, `sqlite`。 |

---

## 輸出檔案說明

### 1. 預設產出的 Excel 報表 (`NTPU_News_Analysis_...xlsx`)
這是一個用來**檢查資料品質與統計**的報告，裡面包含三個分頁 (Sheet)：
1. **每日統計 (Daily Stats)**：列出每天的新聞總則數。
2. **缺失清單 (Empty Content)**：列出「正文解析失敗」的異常新聞清單（此新版程式應為空）。
3. **摘要 (Summary)**：總處理數量、總解析新聞則數（`Total Articles Parse`）、耗時與缺失率。

### 2. 欄位定義 (導出格式套用此欄位)
匯出的完整資料（CSV、SQLite、JSONL）皆包含以下 11 個欄位：
- `id`: 新聞編號 (e.g. "101051966")
- `newspaper`: 報紙名稱 (e.g. "聯合報")
- `date`: 日期 (e.g. "1990-01-02")
- `title`: 標題
- `subtitle`: 副標題
- `author`: 作者/記者
- `extra1`: 補充資訊1
- `extra2`: 補充資訊2
- `category`: 版面分類 (e.g. "文化．藝術")
- `page`: 版面/頁碼 (e.g. "17")
- `content`: **新聞正文（已合併所有跨行的段落）**
