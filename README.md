# United Daily News Parser & Geopolitical Keyword Pipeline

本專案用於解析 1990–2024 年（420 個月）聯合報歷史新聞原始資料，並結合繁體中文自然語言處理（NLP）方法擴增地緣政治關鍵詞庫，最終產出可分析的結構化資料集與時間序列視覺化圖表。

## 專案流程總覽

1. **地緣政治關鍵詞擴增（NLP）**
   - 以 *Measuring Geopolitical Risk* (Caldara & Iacoviello, AER) 基準詞庫與國家圖書館學術期刊語料為基礎。
   - 運用 **CKIP 斷詞與詞性標註**、連續名詞複合詞合併，並透過 **SimCSE 中文語意嵌入模型** 計算上下文詞向量與 Cosine Similarity，依詞性過濾擴增繁體中文地緣政治關鍵詞。
2. **歷史新聞清洗與結構化解析**
   - 以區塊導向（Block-based）邏輯與正則表達式處理跨行長篇正文與舊編碼亂碼。
   - 支援互動式查詢（依版面、關鍵字、日／月／年粒度篩選）與批次處理。
   - 匯出 **Parquet**（亦支援 SQLite / CSV / JSONL）、多工作表 Excel 統計報表與 4 種時間序列／版面分布圖。

## 檔案說明

- [`關鍵字建立.md`](./關鍵字建立.md)：繁體中文地緣政治關鍵詞擴增流程與管線函數說明（CKIP + SimCSE）。
- [`parse_news.md`](./parse_news.md)：聯合報新聞解析器使用手冊、互動查詢流程與輸出欄位定義。
- [`parse_news.py`](./parse_news.py)：新聞解析、關鍵字比對、統計報表與圖表產出主程式。
