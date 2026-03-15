# 聯合報新聞資料解析器 (United Daily News Parser) - Category與 Top10核心關鍵字 升級版

這是一個專門用來解析「台北大學 NTPU 聯合報」歷史新聞資料集（1990-2024）的 Python 腳本。
程式使用「區塊導向 (Block-based)」的邏輯，能夠精準處理跨行的長篇新聞正文，並解決舊有資料的編碼（亂碼）問題。此版本加入了地緣政治關鍵字的比對功能，能夠自動統整新聞是否命中您指定的關鍵字清單與前十大 (Top 10) 核心關鍵字。

## 系統需求
- Python 3.8+
- 必需套件：`pandas`, `openpyxl`

安裝套件：
```bash
pip install pandas openpyxl
```

---

## 快速開始

將 `parse_news.py` 與 `台灣地緣政治關鍵字.xlsx` 放在包含所有 `UN_NTPU_YYYY-MM` 資料夾的同一層目錄下，然後打開終端機 (命令提示字元或 PowerShell) 執行：

### 1. 解析全部資料 (最常用)
```bash
python parse_news.py --all --keyword-file 台灣地緣政治關鍵字.xlsx
```
> **說明**：自動掃描當前目錄下所有的 `UN_NTPU_YYYY-MM` 資料夾並進行解析，同時載入關鍵字進行比對。最後會產出「綜合分析報表 (Excel)」與「階層式 JSON 檔」。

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
| `--keyword-file` | `台灣地緣政治關鍵字.xlsx` | 指定關鍵字檔案位置，會自動依據 `freq` 欄位抓取 Top 10 關鍵字比對。 |
| `--export` | 無 | (`csv`, `jsonl`, `sqlite`) 歷史保留參數。 |

---

## 輸出檔案說明

新版程式執行後會固定產出以下兩種檔案：

### 1. 階層式 JSON 資料庫 (`NTPU_News_Hierarchical_...json`)
依據 `日期 -> 版面分類 (Category)` 的階層結構儲存所有新聞內容，方便後續程式或大語言模型讀取與查詢。

### 2. 綜合分析報表 (`NTPU_News_Analysis_...xlsx`)
包含多個分頁 (Sheet)，提供詳細的新聞與關鍵字統整數據：
1. **每日統計**：列出每天的總新聞數與正文缺失數。
2. **版面(Category)統計**：各日期、各版面的新聞數量。
3. **關鍵字統計_總計**：每日命中「全部關鍵字」的新聞篇數。
4. **關鍵字統計_各版面**：各版面命中「全部關鍵字」的新聞篇數。
5. **Top10關鍵字統計_總計**：每日命中「Top 10 關鍵字」的新聞篇數。
6. **Top10關鍵字統計_各版面**：各版面命中「Top 10 關鍵字」的新聞篇數。
7. **匹配片段摘錄**：列出有命中關鍵字的新聞日期、版面、標題、匹配到的重點關鍵字，以及前後文擷取片段（最多摘錄前 10000 筆）。
8. **摘要**：處理資料夾數、總新聞量、各類關鍵字命中總篇數與總執行時間。

---

## 匯出資料欄位定義

解析後的新聞資料與 JSON 皆包含以下欄位：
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
- `content`: 新聞正文（已合併所有跨行的段落）
- `has_geo_keyword`: 是否有命中全部關鍵字中任意一個 (Boolean)
- `matched_keywords`: 本篇文章命中的所有關鍵字 (以逗號分隔字串)
- `snippets`: 命中關鍵字的前後文字串片段
- `has_top10_keyword`: 是否有命中 Top 10 關鍵字中任意一個 (Boolean)
