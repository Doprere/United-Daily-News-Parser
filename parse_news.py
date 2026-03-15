# -*- coding: utf-8 -*-
"""
聯合報新聞資料解析器 (United Daily News Parser) - Category與 Top10核心關鍵字 升級版
"""

import os
import sys
import re
import csv
import json
import argparse
import sqlite3
import time
import io
from pathlib import Path
from typing import List, Dict, Any, Tuple

import pandas as pd

# ============================================================================
# 常數與正則表達式
# ============================================================================

ARTICLE_START_PATTERN = re.compile(r'^"(\d+)","([^"]+)","(\d{4}-\d{2}-\d{2})"')

FIELD_NAMES = [
    "id", "newspaper", "date", "title", "subtitle", "author", 
    "extra1", "extra2", "category", "page", "content"
]

# ============================================================================
# 核心解析邏輯
# ============================================================================

def _clean_content(text: str) -> str:
    if not text:
        return ""
    text = text.strip()
    if text.startswith('"') and text.endswith('"'):
        text = text[1:-1]
    return text.strip()

def load_keywords(filepath: str) -> Tuple[List[str], List[str]]:
    """讀取地緣政治關鍵字檔案，並根據 freq 排序抓取前 10 大關鍵字。"""
    all_keywords = []
    top10_keywords = []
    
    if not os.path.exists(filepath):
        print(f"[警告] 找不到關鍵字檔案: {filepath}，將跳過關鍵字比對。")
        return all_keywords, top10_keywords
        
    try:
        if filepath.endswith('.xlsx') or filepath.endswith('.xls'):
            df_kw = pd.read_excel(filepath)
        else:
            df_kw = pd.read_csv(filepath)

        # 確保欄位名稱小寫以防大小寫不一致
        df_kw.columns = [col.lower().strip() for col in df_kw.columns]

        # 如果有 freq 欄位，依照 freq 降序排列
        if 'freq' in df_kw.columns:
            df_kw = df_kw.sort_values(by='freq', ascending=False)

        # 抓取 keywords
        if 'keywords' in df_kw.columns:
            all_keywords = df_kw['keywords'].dropna().astype(str).tolist()
        else:
            all_keywords = df_kw.iloc[:, 0].dropna().astype(str).tolist()
            
        # 取得 Top 10 核心關鍵字
        top10_keywords = all_keywords[:10]
        
        print(f"[*] 成功載入 {len(all_keywords)} 個地緣政治關鍵字。")
        print(f"[*] 擷取 Top 10 核心關鍵字: {', '.join(top10_keywords)}")
        
    except Exception as e:
        print(f"[錯誤] 讀取關鍵字檔案失敗: {e}")
        
    return all_keywords, top10_keywords

def parse_single_file(filepath: str, all_keywords: List[str], top10_keywords: List[str]) -> List[Dict[str, Any]]:
    articles = []
    content = None
    
    for enc in ["utf-8-sig", "utf-8", "big5", "cp950"]:
        try:
            with open(filepath, "r", encoding=enc) as f:
                content = f.read()
            break
        except Exception:
            continue
            
    if content is None:
        return []

    lines = content.splitlines()
    start_indices = [i for i, line in enumerate(lines) if ARTICLE_START_PATTERN.match(line.strip())]
    if not start_indices:
        return []

    for idx, start_row in enumerate(start_indices):
        end_row = start_indices[idx + 1] if idx + 1 < len(start_indices) else len(lines)
        block = lines[start_row:end_row]
        
        if not block:
            continue
            
        first_line = block[0].strip()
        try:
            reader = csv.reader([first_line])
            fields = next(reader)
        except Exception:
            fields = [first_line]

        article = {}
        for i in range(10):
            article[FIELD_NAMES[i]] = fields[i].strip() if i < len(fields) else ""
            
        main_content = ""
        if len(fields) >= 11:
            main_content = ",".join(fields[10:])
            
        if len(block) > 1:
            remaining_rows = "\n".join(block[1:]).strip()
            if main_content:
                main_content += "\n" + remaining_rows
            else:
                main_content = remaining_rows
                
        article["content"] = _clean_content(main_content)
        
        # --- 關鍵字比對 ---
        text_to_search = article.get("title", "") + " " + article.get("content", "")
        
        # 1. 完整關鍵字比對與片段擷取
        matched_kws = []
        snippets = []
        for kw in all_keywords:
            idx_found = text_to_search.find(kw)
            if idx_found != -1:
                matched_kws.append(kw)
                start_idx = max(0, idx_found - 30)
                end_idx = min(len(text_to_search), idx_found + len(kw) + 30)
                snippet = text_to_search[start_idx:end_idx].replace('\n', ' ')
                snippets.append(f"[{kw}] ...{snippet}...")
                
        article["has_geo_keyword"] = len(matched_kws) > 0
        article["matched_keywords"] = ", ".join(matched_kws)
        article["snippets"] = " | ".join(snippets[:3]) 
        
        # 2. 獨立判斷是否包含 Top 10 關鍵字
        article["has_top10_keyword"] = any(kw in text_to_search for kw in top10_keywords)
        
        articles.append(article)
        
    return articles

def run_pipeline(base_dir: str, num_months: int = 9999, keyword_file: str = "台灣地緣政治關鍵字.xlsx"):
    start_time = time.time()
    base_path = Path(base_dir)
    folders = sorted([d for d in base_path.iterdir() if d.is_dir() and d.name.startswith("UN_NTPU_")])
    
    selected_folders = folders[:num_months]
    print(f"[*] 找到 {len(folders)} 個資料夾，將處理前 {len(selected_folders)} 個...")

    all_keywords, top10_keywords = load_keywords(keyword_file)
    all_data = []
    empty_logs = []

    for folder in selected_folders:
        print(f"    -> 正在處理: {folder.name}", end='\r')
        txt_files = sorted(folder.glob("*.txt"))
        
        for txt_file in txt_files:
            articles = parse_single_file(str(txt_file), all_keywords, top10_keywords)
            if not articles: continue
            
            date_match = re.search(r"(\d{4}-\d{2}-\d{2})", txt_file.name)
            date_str = date_match.group(1) if date_match else txt_file.stem
            
            for a in articles:
                if not a["date"]: a["date"] = date_str
                if not a["category"]: a["category"] = "未分類"
                
                if not a["content"]:
                    empty_logs.append({
                        "ID": a["id"],
                        "日期": a["date"],
                        "標題": a["title"],
                        "版面分類": a["category"],
                        "來源檔案": txt_file.name
                    })
                all_data.append(a)

    print("\n[*] 解析完成，正在進行資料統計與匯出...")
    
    df = pd.DataFrame(all_data)
    if df.empty:
        print("[警告] 沒有解析到任何資料。")
        return []

    # 1. 產生階層式 JSON
    hierarchical_data = {}
    for item in all_data:
        d = item['date']
        c = item['category']
        if d not in hierarchical_data:
            hierarchical_data[d] = {}
        if c not in hierarchical_data[d]:
            hierarchical_data[d][c] = []
        hierarchical_data[d][c].append(item)

    json_filename = f"NTPU_News_Hierarchical_{len(selected_folders)}months.json"
    with open(json_filename, 'w', encoding='utf-8') as f:
        json.dump(hierarchical_data, f, ensure_ascii=False, indent=2)
    print(f"[OK] 階層式 JSON 已匯出至: {json_filename}")

    # 2. 計算各項統計數據
    daily_stats = df.groupby('date').size().reset_index(name='總新聞數')
    empty_counts = df[df['content'] == ''].groupby('date').size().reset_index(name='正文缺失數')
    daily_stats = pd.merge(daily_stats, empty_counts, on='date', how='left').fillna(0)

    category_stats = df.groupby(['date', 'category']).size().reset_index(name='新聞數量')

    # [全部關鍵字] 統計
    geo_total = df.groupby('date').agg(
        當日總新聞數=('id', 'count'),
        全部關鍵字涵蓋篇數=('has_geo_keyword', 'sum')
    ).reset_index()

    geo_category = df.groupby(['date', 'category']).agg(
        該版總新聞數=('id', 'count'),
        該版全部關鍵字涵蓋篇數=('has_geo_keyword', 'sum')
    ).reset_index()

    # [Top 10 關鍵字] 統計 (依據您的需求新增)
    top10_total = df.groupby('date').agg(
        當日總新聞數=('id', 'count'),
        Top10關鍵字涵蓋篇數=('has_top10_keyword', 'sum')
    ).reset_index()

    top10_category = df.groupby(['date', 'category']).agg(
        該版總新聞數=('id', 'count'),
        該版Top10關鍵字涵蓋篇數=('has_top10_keyword', 'sum')
    ).reset_index()

    # 擷取片段
    snippet_df = df[df['has_geo_keyword'] == True][['date', 'category', 'title', 'matched_keywords', 'snippets']]

    # 3. 匯出至 Excel
    output_filename = f"NTPU_News_Analysis_{len(selected_folders)}months.xlsx"
    elapsed = time.time() - start_time
    summary_data = {
        "指標": ["處理資料夾數", "總新聞量", "命中全部關鍵字篇數", "命中Top10關鍵字篇數", "總執行時間 (秒)"],
        "數值": [
            len(selected_folders), len(df), df['has_geo_keyword'].sum(), df['has_top10_keyword'].sum(), f"{elapsed:.1f}"
        ]
    }
    
    def save_excel(filename):
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            daily_stats.to_excel(writer, sheet_name='每日統計', index=False)
            category_stats.to_excel(writer, sheet_name='版面(Category)統計', index=False)
            
            # 全部關鍵字統計
            geo_total.to_excel(writer, sheet_name='關鍵字統計_總計', index=False)
            geo_category.to_excel(writer, sheet_name='關鍵字統計_各版面', index=False)
            
            # Top10 關鍵字統計 (新加入)
            top10_total.to_excel(writer, sheet_name='Top10關鍵字統計_總計', index=False)
            top10_category.to_excel(writer, sheet_name='Top10關鍵字統計_各版面', index=False)
            
            snippet_df.head(10000).to_excel(writer, sheet_name='匹配片段摘錄', index=False) 
            pd.DataFrame(summary_data).to_excel(writer, sheet_name='摘要', index=False)
            
    try:
        save_excel(output_filename)
        print(f"[OK] 綜合分析報表已儲存至: {output_filename}")
    except PermissionError:
        fallback_name = f"NTPU_News_Analysis_{len(selected_folders)}months_{int(time.time())}.xlsx"
        print(f"\n[警告] 檔案 '{output_filename}' 正在被開啟中，已存為: {fallback_name}")
        save_excel(fallback_name)
    except Exception as e:
        print(f"[Error] Excel 儲存失敗: {e}")
        
    return all_data

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--base-dir", default=".", help="資料集根目錄")
    parser.add_argument("--months", type=int, default=9999, help="處理月份數")
    parser.add_argument("--all", action="store_true", help="解析所有資料")
    parser.add_argument("--export", choices=["csv", "jsonl", "sqlite"])
    parser.add_argument("--keyword-file", default="台灣地緣政治關鍵字.xlsx", help="地緣政治關鍵字檔案")
    
    args = parser.parse_args()
    base_dir = os.path.abspath(args.base_dir)
    num_months = 9999 if args.all else args.months
    
    print("-" * 50)
    print(" 聯合報新聞解析器 (Category與 Top10核心關鍵字 升級版)")
    print("-" * 50)
    
    run_pipeline(base_dir, num_months, args.keyword_file)

if __name__ == "__main__":
    if sys.platform == "win32" and hasattr(sys.stdout, "buffer"):
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    main()