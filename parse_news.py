# -*- coding: utf-8 -*-
"""
聯合報新聞資料解析器 (United Daily News Parser) - 改進版
=====================================================
解析台北大學「NTPU 聯合報」新聞資料集 (1990-2024)。

功能特點:
1. 區塊導向解析 (Block-based)：精確提取 metadata 與跨行正文。
2. 品質統計：自動偵測正文缺失情形。
3. 多分頁 Excel：輸出每日統計、缺失清單與摘要。

用法:
    python parse_news.py --months 2          # 測試前 2 個月
    python parse_news.py --all               # 解析全量資料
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
from collections import Counter
from typing import List, Dict, Any, Optional

import pandas as pd

# ============================================================================
# 常數與正則表達式
# ============================================================================

# 每則新聞的起始行判定： "數字ID","報紙名稱","YYYY-MM-DD"
ARTICLE_START_PATTERN = re.compile(r'^"(\d+)","([^"]+)","(\d{4}-\d{2}-\d{2})"')

FIELD_NAMES = [
    "id", "newspaper", "date", "title", "subtitle", "author", 
    "extra1", "extra2", "category", "page", "content"
]

# ============================================================================
# 核心解析邏輯
# ============================================================================

def _clean_content(text: str) -> str:
    """清理正文中的多餘引號與空白。"""
    if not text:
        return ""
    # 移除頭尾引號與常見的 CSV 殘留
    text = text.strip()
    if text.startswith('"') and text.endswith('"'):
        text = text[1:-1]
    return text.strip()

def parse_single_file(filepath: str) -> List[Dict[str, str]]:
    """以區塊為單位解析單一 .txt 檔案。"""
    articles = []
    content = None
    
    # 自動偵測編碼 (優先使用 UTF-8)
    for enc in ["utf-8-sig", "utf-8", "big5", "cp950"]:
        try:
            with open(filepath, "r", encoding=enc) as f:
                content = f.read()
            # 簡易驗證：如果是 Big5，讀取 UTF-8 通常會失敗或產生大量亂碼
            # 逆向地，如果是 UTF-8，用 Big5 讀取會產生大量不可讀的高位字元
            # 我們優先信任 UTF-8
            break
        except Exception:
            continue
            
    if content is None:
        return []

    lines = content.splitlines()
    
    # 1. 找出所有新聞的起始行索引
    start_indices = [i for i, line in enumerate(lines) if ARTICLE_START_PATTERN.match(line.strip())]
    if not start_indices:
        return []

    # 2. 依區塊處理每則新聞
    for idx, start_row in enumerate(start_indices):
        end_row = start_indices[idx + 1] if idx + 1 < len(start_indices) else len(lines)
        block = lines[start_row:end_row]
        
        if not block:
            continue
            
        # 第一行包含 Metadata
        first_line = block[0].strip()
        # 處理 CSV 引號
        try:
            reader = csv.reader([first_line])
            fields = next(reader)
        except Exception:
            fields = [first_line]

        article = {}
        # 填充前 10 個欄位 (id ~ page)
        for i in range(10):
            article[FIELD_NAMES[i]] = fields[i].strip() if i < len(fields) else ""
            
        # 第 11 個欄位開始即為正文 (跨行處理)
        main_content = ""
        if len(fields) >= 11:
            main_content = ",".join(fields[10:]) # 處理第一行剩餘部分
            
        # 合併後續行
        if len(block) > 1:
            remaining_rows = "\n".join(block[1:]).strip()
            if main_content:
                main_content += "\n" + remaining_rows
            else:
                main_content = remaining_rows
                
        article["content"] = _clean_content(main_content)
        articles.append(article)
        
    return articles

def run_pipeline(base_dir: str, num_months: int = 9999):
    """執行完整解析、統計與匯出流程。"""
    start_time = time.time()
    base_path = Path(base_dir)
    folders = sorted([d for d in base_path.iterdir() if d.is_dir() and d.name.startswith("UN_NTPU_")])
    
    selected_folders = folders[:num_months]
    print(f"[*] 找到 {len(folders)} 個資料夾，將處理前 {len(selected_folders)} 個...")

    all_data = []
    daily_stats = [] # 儲存每日統計
    empty_logs = []  # 儲存缺失正文的新聞資訊

    for folder in selected_folders:
        print(f"    -> 正在處理: {folder.name}", end='\r')
        txt_files = sorted(folder.glob("*.txt"))
        
        for txt_file in txt_files:
            articles = parse_single_file(str(txt_file))
            if not articles: continue
            
            # 日期統計
            date_str = ""
            date_match = re.search(r"(\d{4}-\d{2}-\d{2})", txt_file.name)
            date_str = date_match.group(1) if date_match else txt_file.stem
            
            total_count = len(articles)
            empty_count = 0
            
            for a in articles:
                if not a["content"]:
                    empty_count += 1
                    empty_logs.append({
                        "ID": a["id"],
                        "日期": a["date"] or date_str,
                        "標題": a["title"],
                        "分類": a["category"],
                        "來源檔案": txt_file.name
                    })
                all_data.append(a)
                
            daily_stats.append({
                "日期": date_str,
                "總新聞數": total_count,
                "正文缺失數": empty_count
            })

    print("\n[*] 解析完成，正在生成報表...")
    
    # 匯出 Excel
    output_filename = f"NTPU_News_Analysis_{len(selected_folders)}months.xlsx"
    export_to_excel(daily_stats, empty_logs, output_filename, start_time, len(selected_folders), len(all_data))
    
    return all_data

def export_to_excel(daily_stats, empty_logs, filename, start_time, folder_count, total_articles):
    """產出多分頁 Excel 報表。"""
    elapsed = time.time() - start_time
    summary_data = {
        "指標": ["處理資料夾數", "總新聞量", "總缺失數", "缺失率", "總執行時間 (秒)"],
        "數值": [
            folder_count, 
            total_articles, 
            len(empty_logs), 
            f"{(len(empty_logs)/total_articles*100):.2f}%" if total_articles > 0 else "0%",
            f"{elapsed:.1f}"
        ]
    }
    
    try:
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            pd.DataFrame(daily_stats).to_excel(writer, sheet_name='每日統計', index=False)
            pd.DataFrame(empty_logs).to_excel(writer, sheet_name='缺失清單', index=False)
            pd.DataFrame(summary_data).to_excel(writer, sheet_name='摘要', index=False)
        print(f"[OK] 報表已儲存至: {filename}")
    except Exception as e:
        print(f"[Error] Excel 儲存失敗: {e}")

# ============================================================================
# Main Entry
# ============================================================================

def main():
    parser = argparse.ArgumentParser(description="United Daily News Parser")
    parser.add_argument("--base-dir", default=".", help="資料集根目錄")
    parser.add_argument("--months", type=int, default=9999, help="處理月份數")
    parser.add_argument("--all", action="store_true", help="解析所有資料")
    parser.add_argument("--export", choices=["csv", "jsonl", "sqlite"], help="額外匯出格式")
    
    args = parser.parse_args()
    
    # 確保 base_dir 是絕對路徑
    base_dir = os.path.abspath(args.base_dir)
    num_months = 9999 if args.all else args.months
    
    print("-" * 50)
    print(" 聯合報新聞資料解析器 (Alignment Refactored)")
    print("-" * 50)
    
    results = run_pipeline(base_dir, num_months)
    
    # 處理額外匯出
    if args.export and results:
        df = pd.DataFrame(results)
        out_base = f"full_export_{num_months}months"
        if args.export == "csv":
            df.to_csv(out_base + ".csv", index=False, encoding="utf-8-sig")
            print(f"[OK] 完整資料已匯出至 CSV")
        elif args.export == "jsonl":
            df.to_json(out_base + ".jsonl", orient="records", lines=True, force_ascii=False)
            print(f"[OK] 完整資料已匯出至 JSONL")
        elif args.export == "sqlite":
            conn = sqlite3.connect(out_base + ".db")
            df.to_sql("articles", conn, if_exists="replace", index=False)
            conn.close()
            print(f"[OK] 完整資料已匯出至 SQLite")

if __name__ == "__main__":
    # 在 Windows 上強制使用 UTF-8 輸出，避免終端機亂碼
    if sys.platform == "win32" and hasattr(sys.stdout, "buffer"):
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
        
    main()
