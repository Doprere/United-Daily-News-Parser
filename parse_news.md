# 聯合報新聞資料解析器 (United Daily News Parser) - 互動式查詢版

這是一個專門用來解析「台北大學 NTPU 聯合報」歷史新聞資料集（1990-2024）的 Python 腳本。
程式使用「區塊導向 (Block-based)」的邏輯，能夠精準處理跨行的長篇新聞正文，並解決舊有資料的編碼（亂碼）問題。此版本加入了地緣政治關鍵字的比對功能，能夠自動統整新聞是否命中您指定的關鍵字清單與前十大 (Top 10) 核心關鍵字。

**v2 更新重點：**
- 新增**互動式查詢模式**：可依版面、關鍵字、時間粒度篩選資料
- 自動產生 **4 種時間序列圖表**（趨勢、命中率、命中篇數、版面堆疊圖）
- 資料匯出格式從 JSON 改為 **Parquet**，檔案更小、讀取更快
- Excel 新增 **Unique 版面總覽** 工作表與不重複版面數統計
- 版面堆疊圖採用**高對比度調色盤**，「其他」固定灰色

## 系統需求
- Python 3.8+
- 必需套件：`pandas`, `openpyxl`, `matplotlib`, `pyarrow`

安裝套件：
```bash
pip install pandas openpyxl matplotlib pyarrow
```

---

## 快速開始

將 `parse_news.py` 與 `台灣地緣政治關鍵字.xlsx` 放在包含所有 `UN_NTPU_YYYY-MM` 資料夾的同一層目錄下，然後打開終端機執行。

### 互動式查詢模式（預設）
```bash
python parse_news.py
```
> 程式會先解析全部資料，接著進入互動選單讓您選擇查詢條件，最後依據設定輸出圖表與 Excel。

### 批次模式（原始行為）
```bash
python parse_news.py --batch --all --keyword-file 台灣地緣政治關鍵字.xlsx
```
> 不進入互動選單，直接掃描所有資料夾並輸出完整統計報表與 Parquet。

### 小範圍測試（例如先測 3 個月）
```bash
python parse_news.py --batch --months 3
```

---

## 互動式查詢流程

執行 `python parse_news.py` 後，依序出現以下選單：

```
[1] 查詢模式
    1. 總覽模式 — 全部資料統計
    2. 版面篩選 — 選擇特定 category
    3. 關鍵字篩選 — 依關鍵字過濾
    4. Top10 關鍵字 — 僅看前10大關鍵字

[2] 時間粒度
    1. 每日 (daily)
    2. 每月 (monthly)
    3. 每年 (yearly)

[3] 時間範圍
    1. 全部時間
    2. 自訂範圍（輸入起迄年月，如 1990-01 ~ 2000-12）

[4] 輸出格式
    1. 僅時間序列圖
    2. 僅 Excel
    3. 兩者皆輸出
```

- 選「版面篩選」→ 列出所有 category 可多選
- 選「關鍵字篩選」→ 可從清單選取或手動輸入

---

## 輸出圖表（互動模式）

根據篩選條件與時間粒度自動產生 4 張 PNG 圖表：

1. **新聞數量趨勢** — 折線圖，X 軸為時間，Y 軸為新聞篇數
2. **關鍵字命中率** — 折線圖，Y 軸為命中比例 (%)
3. **關鍵字命中篇數** — 折線圖，Y 軸為絕對篇數
4. **版面分布堆疊圖** — 堆疊面積圖，前 10 大版面各用高對比色，「其他」為灰色

圖表檔名格式：`query_{粒度}_{模式}_{時間範圍}_*.png`

---

## 進階匯出選項

除了預設產生的 Excel 統計報表外，可透過 `--export` 參數將完整新聞內容匯出：

### 匯出為 SQLite 資料庫（推薦）
```bash
python parse_news.py --batch --all --export sqlite
```

### 匯出為 CSV 檔案
```bash
python parse_news.py --batch --all --export csv
```

### 匯出為 JSONL (JSON Lines) 檔案
```bash
python parse_news.py --batch --all --export jsonl
```

---

## 參數列表總覽

| 參數 | 預設值 | 說明 |
| :--- | :--- | :--- |
| `--base-dir` | `.` (當前目錄) | 指定包含新聞資料夾的根目錄路徑。 |
| `--months` | `9999` (全範圍) | 指定要處理前 N 個月份的資料夾（測試用）。 |
| `--all` | `False` | 加上此旗標表示處理所有資料夾。 |
| `--keyword-file` | `台灣地緣政治關鍵字.xlsx` | 指定關鍵字檔案位置。 |
| `--export` | 無 | (`csv`, `jsonl`, `sqlite`) 額外匯出完整新聞資料。 |
| `--batch` | `False` | 批次模式，不進入互動選單（向後相容）。 |

---

## 輸出檔案說明

### 1. Parquet 資料檔 (`NTPU_News_Hierarchical_...parquet`)
以 Parquet 格式儲存所有新聞資料（含欄位與關鍵字比對結果），檔案小、讀取快速，適合後續以 pandas 或其他工具進行分析。

讀取方式：
```python
import pandas as pd
df = pd.read_parquet("NTPU_News_Hierarchical_420months.parquet")
```

### 2. 綜合分析報表 (`NTPU_News_Analysis_...xlsx`)
包含多個分頁 (Sheet)：

1. **每日統計**：每天的總新聞數與正文缺失數。
2. **版面(Category)統計**：各日期、各版面的新聞數量。
3. **Unique版面總覽**：所有不重複版面清單，含新聞數量、關鍵字命中篇數、Top10 命中篇數、佔比(%)。
4. **關鍵字統計_總計**：每日命中「全部關鍵字」的新聞篇數。
5. **關鍵字統計_各版面**：各版面命中「全部關鍵字」的新聞篇數。
6. **Top10關鍵字統計_總計**：每日命中「Top 10 關鍵字」的新聞篇數。
7. **Top10關鍵字統計_各版面**：各版面命中「Top 10 關鍵字」的新聞篇數。
8. **匹配片段摘錄**：命中關鍵字的新聞標題與前後文片段（最多 10000 筆）。
9. **摘要**：處理資料夾數、總新聞量、不重複版面數、各類關鍵字命中總篇數與執行時間。

---

## 匯出資料欄位定義

解析後的新聞資料包含以下欄位：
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
- `content`: 新聞正文（已合併所有跨行段落）
- `has_geo_keyword`: 是否命中全部關鍵字中任一個 (Boolean)
- `matched_keywords`: 命中的所有關鍵字（逗號分隔）
- `snippets`: 命中關鍵字的前後文片段
- `has_top10_keyword`: 是否命中 Top 10 關鍵字中任一個 (Boolean)
