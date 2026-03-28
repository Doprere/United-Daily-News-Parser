# -*- coding: utf-8 -*-
"""
聯合報新聞資料解析器 (United Daily News Parser) - 互動式查詢版
支援互動選單與批次模式，可依版面、關鍵字、時間粒度篩選並產生圖表與 Excel。
"""

import os
import sys
import re
import csv
import argparse
import sqlite3
import time
import io
from pathlib import Path
from typing import List, Dict, Any, Tuple, Optional

import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm

# ============================================================================
# 常數與正則表達式
# ============================================================================

ARTICLE_START_PATTERN = re.compile(r'^"(\d+)","([^"]+)","(\d{4}-\d{2}-\d{2})"')

FIELD_NAMES = [
    "id", "newspaper", "date", "title", "subtitle", "author", 
    "extra1", "extra2", "category", "page", "content"
]

# ============================================================================
# 中文字型設定
# ============================================================================

def _setup_chinese_font():
    """設定 matplotlib 中文字型"""
    candidates = ['Microsoft JhengHei', 'Microsoft YaHei', 'SimHei', 'Arial Unicode MS']
    for font_name in candidates:
        matches = [f for f in fm.fontManager.ttflist if font_name.lower() in f.name.lower()]
        if matches:
            plt.rcParams['font.sans-serif'] = [font_name]
            plt.rcParams['axes.unicode_minus'] = False
            return
    print("[警告] 找不到中文字型，圖表中文可能顯示為方塊。")

# ============================================================================
# 互動式選單
# ============================================================================

def _input_choice(prompt: str, valid: range) -> int:
    """取得使用者的數字選擇"""
    while True:
        try:
            choice = int(input(prompt).strip())
            if choice in valid:
                return choice
        except (ValueError, EOFError):
            pass
        print(f"  請輸入 {valid.start}~{valid.stop - 1} 之間的數字。")

def _input_multi_choice(prompt: str, valid: range) -> List[int]:
    """取得使用者的多選數字（逗號分隔）"""
    while True:
        raw = input(prompt).strip()
        try:
            choices = [int(x.strip()) for x in raw.split(',')]
            if all(c in valid for c in choices):
                return choices
        except (ValueError, EOFError):
            pass
        print(f"  請輸入 {valid.start}~{valid.stop - 1} 之間的數字，多選用逗號分隔。")

def select_categories(all_categories: List[str]) -> List[str]:
    """手動輸入版面名稱，程式自動模糊配對"""
    print(f"\n--- 版面篩選（共 {len(all_categories)} 種版面）---")
    print("  直接輸入版面名稱（可多個，逗號分隔）")
    print("  支援部分比對，例如輸入「焦點」可配對到「焦點」「焦點新聞」等")
    raw = input("  > ").strip()
    if not raw:
        print("  [提示] 未輸入任何內容，將使用全部版面。")
        return all_categories

    queries = [q.strip() for q in raw.split(',') if q.strip()]
    selected = []
    for q in queries:
        # 完全匹配優先
        exact = [c for c in all_categories if c == q]
        if exact:
            selected.extend(exact)
            continue
        # 部分匹配
        partial = [c for c in all_categories if q in c]
        if partial:
            if len(partial) == 1:
                selected.extend(partial)
            else:
                print(f"\n  「{q}」配對到多個版面:")
                for i, p in enumerate(partial, 1):
                    print(f"    {i}. {p}")
                print(f"    0. 全部選取")
                pick = input("  選擇編號（逗號分隔）: ").strip()
                if pick == '0' or pick == '':
                    selected.extend(partial)
                else:
                    try:
                        indices = [int(x.strip()) for x in pick.split(',')]
                        selected.extend(partial[i - 1] for i in indices if 1 <= i <= len(partial))
                    except ValueError:
                        print(f"  [警告] 輸入無效，跳過「{q}」")
        else:
            print(f"  [警告] 找不到包含「{q}」的版面，跳過。")

    selected = list(dict.fromkeys(selected))  # 去重保序
    if not selected:
        print("  [提示] 無有效配對，將使用全部版面。")
        return all_categories
    print(f"  已選擇 {len(selected)} 個版面: {', '.join(selected)}")
    return selected

def select_keywords(all_keywords: List[str]) -> List[str]:
    """關鍵字選取：從清單選 或 手動輸入"""
    print("\n--- 關鍵字篩選方式 ---")
    print("  1. 從清單中選取")
    print("  2. 手動輸入關鍵字")
    method = _input_choice("  > ", range(1, 3))

    if method == 1:
        print("\n--- 可選關鍵字 ---")
        cols = 3
        for i, kw in enumerate(all_keywords, 1):
            end_char = '\n' if i % cols == 0 else '    '
            print(f"  {i:3d}. {kw:<10s}", end=end_char)
        print()
        print(f"\n  輸入編號（可多選，逗號分隔）")
        choices = _input_multi_choice("  > ", range(1, len(all_keywords) + 1))
        selected = [all_keywords[c - 1] for c in choices]
    else:
        raw = input("  輸入關鍵字（逗號分隔）: ").strip()
        selected = [kw.strip() for kw in raw.split(',') if kw.strip()]

    print(f"  已選擇關鍵字: {', '.join(selected)}")
    return selected

def prompt_date_range() -> Tuple[Optional[str], Optional[str]]:
    """詢問時間範圍"""
    print("\n--- 時間範圍 ---")
    print("  1. 全部時間")
    print("  2. 自訂範圍")
    choice = _input_choice("  > ", range(1, 3))

    if choice == 1:
        return None, None

    start = input("  起始年月 (格式 YYYY-MM，例如 1990-01): ").strip()
    end = input("  結束年月 (格式 YYYY-MM，例如 2000-12): ").strip()
    return start, end

def interactive_menu(all_keywords: List[str], all_categories: List[str]) -> Dict[str, Any]:
    """主互動選單，回傳查詢設定 dict"""
    print("\n" + "=" * 50)
    print("  聯合報新聞互動查詢系統")
    print("=" * 50)

    # [1] 查詢模式
    print("\n[1] 查詢模式")
    print("  1. 總覽模式 — 全部資料統計")
    print("  2. 版面篩選 — 選擇特定 category")
    print("  3. 關鍵字篩選 — 依關鍵字過濾")
    print("  4. Top10 關鍵字 — 僅看前10大關鍵字")
    mode = _input_choice("  > ", range(1, 5))

    config = {
        'mode': ['overview', 'category', 'keyword', 'top10'][mode - 1],
        'categories': [],
        'keywords': [],
        'granularity': 'daily',
        'date_start': None,
        'date_end': None,
        'output': 'both',
    }

    if mode == 2:
        config['categories'] = select_categories(all_categories)
    elif mode == 3:
        config['keywords'] = select_keywords(all_keywords)

    # [2] 時間粒度
    print("\n[2] 時間粒度")
    print("  1. 每日 (daily)")
    print("  2. 每月 (monthly)")
    print("  3. 每年 (yearly)")
    gran = _input_choice("  > ", range(1, 4))
    config['granularity'] = ['daily', 'monthly', 'yearly'][gran - 1]

    # [3] 時間範圍
    config['date_start'], config['date_end'] = prompt_date_range()

    # [4] 輸出格式
    print("\n[4] 輸出格式")
    print("  1. 僅時間序列圖")
    print("  2. 僅 Excel")
    print("  3. 兩者皆輸出")
    out = _input_choice("  > ", range(1, 4))
    config['output'] = ['chart', 'excel', 'both'][out - 1]

    # 確認
    print("\n--- 查詢設定確認 ---")
    print(f"  模式: {config['mode']}")
    if config['categories']:
        print(f"  版面: {', '.join(config['categories'])}")
    if config['keywords']:
        print(f"  關鍵字: {', '.join(config['keywords'])}")
    print(f"  粒度: {config['granularity']}")
    dr = f"{config['date_start'] or '最早'} ~ {config['date_end'] or '最新'}"
    print(f"  範圍: {dr}")
    print(f"  輸出: {config['output']}")
    print()

    return config

# ============================================================================
# 資料篩選與聚合
# ============================================================================

def filter_data(df: pd.DataFrame, config: Dict[str, Any]) -> pd.DataFrame:
    """根據 config 篩選 DataFrame"""
    filtered = df.copy()

    # 時間範圍篩選
    if config.get('date_start'):
        filtered = filtered[filtered['date'] >= config['date_start']]
    if config.get('date_end'):
        # 將 YYYY-MM 結尾補到月底
        end = config['date_end']
        if len(end) == 7:  # YYYY-MM
            end = end + "-31"
        filtered = filtered[filtered['date'] <= end]

    # 版面篩選
    if config.get('categories'):
        filtered = filtered[filtered['category'].isin(config['categories'])]

    # 關鍵字篩選（篩選包含指定關鍵字的文章）
    if config.get('keywords'):
        custom_kws = config['keywords']
        mask = filtered.apply(
            lambda row: any(kw in (row.get('title', '') + ' ' + row.get('content', '')) for kw in custom_kws),
            axis=1
        )
        filtered = filtered[mask]

    # Top10 模式
    if config.get('mode') == 'top10':
        filtered = filtered[filtered['has_top10_keyword'] == True]

    if filtered.empty:
        print("[警告] 篩選後沒有符合條件的資料。")
    else:
        print(f"[*] 篩選後共 {len(filtered)} 筆資料。")

    return filtered

def aggregate_by_granularity(df: pd.DataFrame, granularity: str) -> pd.DataFrame:
    """將 daily 資料聚合為 monthly/yearly"""
    df = df.copy()
    if granularity == 'monthly':
        df['period'] = df['date'].str[:7]  # YYYY-MM
    elif granularity == 'yearly':
        df['period'] = df['date'].str[:4]  # YYYY
    else:
        df['period'] = df['date']  # daily
    return df

# ============================================================================
# 圖表產生
# ============================================================================

def _build_output_prefix(config: Dict[str, Any]) -> str:
    """產生輸出檔名前綴，並確保對應的子資料夾存在"""
    granularity = config['granularity']
    out_dir = Path('outputs') / granularity
    out_dir.mkdir(parents=True, exist_ok=True)

    parts = ['query', granularity]
    if config.get('mode') != 'overview':
        parts.append(config['mode'])
    if config.get('date_start'):
        parts.append(config['date_start'])
    if config.get('date_end'):
        parts.append(config['date_end'])
    return str(out_dir / '_'.join(parts))

def plot_news_trend(df: pd.DataFrame, config: Dict[str, Any], prefix: str):
    """新聞數量趨勢折線圖"""
    agg = df.groupby('period').size().reset_index(name='新聞數量')
    agg = agg.sort_values('period')

    fig, ax = plt.subplots(figsize=(14, 5))
    ax.plot(range(len(agg)), agg['新聞數量'].values, linewidth=0.8)
    ax.set_title('新聞數量趨勢', fontsize=14)
    ax.set_ylabel('篇數')
    ax.set_xlabel(config['granularity'])

    # X 軸標籤：選取約 10 個刻度
    n = len(agg)
    step = max(1, n // 10)
    ticks = list(range(0, n, step))
    ax.set_xticks(ticks)
    ax.set_xticklabels([agg['period'].iloc[t] for t in ticks], rotation=45, ha='right', fontsize=8)

    plt.tight_layout()
    fname = f"{prefix}_trend.png"
    fig.savefig(fname, dpi=150)
    plt.close(fig)
    print(f"[OK] 圖表已儲存: {fname}")

def plot_keyword_hit_rate(df: pd.DataFrame, config: Dict[str, Any], prefix: str):
    """關鍵字命中率折線圖"""
    agg = df.groupby('period').agg(
        total=('id', 'count'),
        hits=('has_geo_keyword', 'sum')
    ).reset_index()
    agg['命中率(%)'] = (agg['hits'] / agg['total'] * 100).round(2)
    agg = agg.sort_values('period')

    fig, ax = plt.subplots(figsize=(14, 5))
    ax.plot(range(len(agg)), agg['命中率(%)'].values, linewidth=0.8, color='#e74c3c')
    ax.set_title('關鍵字命中率趨勢', fontsize=14)
    ax.set_ylabel('命中率 (%)')
    ax.set_xlabel(config['granularity'])

    n = len(agg)
    step = max(1, n // 10)
    ticks = list(range(0, n, step))
    ax.set_xticks(ticks)
    ax.set_xticklabels([agg['period'].iloc[t] for t in ticks], rotation=45, ha='right', fontsize=8)

    plt.tight_layout()
    fname = f"{prefix}_hit_rate.png"
    fig.savefig(fname, dpi=150)
    plt.close(fig)
    print(f"[OK] 圖表已儲存: {fname}")

def plot_keyword_hit_count(df: pd.DataFrame, config: Dict[str, Any], prefix: str):
    """關鍵字命中篇數折線圖"""
    agg = df.groupby('period').agg(
        命中篇數=('has_geo_keyword', 'sum')
    ).reset_index()
    agg = agg.sort_values('period')

    fig, ax = plt.subplots(figsize=(14, 5))
    ax.plot(range(len(agg)), agg['命中篇數'].values, linewidth=0.8, color='#2ecc71')
    ax.set_title('關鍵字命中篇數趨勢', fontsize=14)
    ax.set_ylabel('篇數')
    ax.set_xlabel(config['granularity'])

    n = len(agg)
    step = max(1, n // 10)
    ticks = list(range(0, n, step))
    ax.set_xticks(ticks)
    ax.set_xticklabels([agg['period'].iloc[t] for t in ticks], rotation=45, ha='right', fontsize=8)

    plt.tight_layout()
    fname = f"{prefix}_hit_count.png"
    fig.savefig(fname, dpi=150)
    plt.close(fig)
    print(f"[OK] 圖表已儲存: {fname}")

_CATEGORY_COLORS = [
    '#e6194b',  # 紅
    '#3cb44b',  # 綠
    '#4363d8',  # 藍
    '#f58231',  # 橙
    '#911eb4',  # 紫
    '#42d4f4',  # 青
    '#f032e6',  # 洋紅
    '#bfef45',  # 萊姆
    '#fabed4',  # 粉
    '#dcbeff',  # 薰衣草
]
_OTHER_COLOR = '#999999'

def plot_category_stacked(df: pd.DataFrame, config: Dict[str, Any], prefix: str):
    """版面分布堆疊面積圖"""
    pivot = df.groupby(['period', 'category']).size().unstack(fill_value=0)
    pivot = pivot.sort_index()

    # 只保留前 10 大版面，其餘歸為「其他」
    top_cats = pivot.sum().nlargest(10).index.tolist()
    other = pivot.drop(columns=top_cats, errors='ignore').sum(axis=1)
    pivot_top = pivot[top_cats]
    has_other = other.sum() > 0
    if has_other:
        pivot_top['其他'] = other

    # 組裝高對比度色表：前 N 個版面用調色盤，「其他」固定灰色
    colors = [_CATEGORY_COLORS[i % len(_CATEGORY_COLORS)] for i in range(len(top_cats))]
    if has_other:
        colors.append(_OTHER_COLOR)

    fig, ax = plt.subplots(figsize=(14, 6))
    pivot_top.plot.area(ax=ax, linewidth=0.3, alpha=0.7, color=colors)
    ax.set_title('版面分布堆疊圖', fontsize=14)
    ax.set_ylabel('篇數')
    ax.set_xlabel(config['granularity'])
    ax.legend(loc='upper left', fontsize=7, ncol=2)

    # X 軸標籤
    n = len(pivot_top)
    step = max(1, n // 10)
    ticks = list(range(0, n, step))
    ax.set_xticks(ticks)
    ax.set_xticklabels([pivot_top.index[t] for t in ticks], rotation=45, ha='right', fontsize=8)

    plt.tight_layout()
    fname = f"{prefix}_category_stacked.png"
    fig.savefig(fname, dpi=150)
    plt.close(fig)
    print(f"[OK] 圖表已儲存: {fname}")

def generate_charts(df: pd.DataFrame, config: Dict[str, Any]):
    """根據設定產生所有圖表"""
    _setup_chinese_font()
    prefix = _build_output_prefix(config)

    plot_news_trend(df, config, prefix)
    plot_keyword_hit_rate(df, config, prefix)
    plot_keyword_hit_count(df, config, prefix)
    plot_category_stacked(df, config, prefix)

# ============================================================================
# 互動式 Excel 輸出
# ============================================================================

def export_interactive_excel(df: pd.DataFrame, config: Dict[str, Any]):
    """根據查詢條件產生對應的 Excel"""
    prefix = _build_output_prefix(config)
    filename = f"{prefix}.xlsx"
    gran = config['granularity']

    # 基本統計
    period_stats = df.groupby('period').agg(
        新聞數量=('id', 'count'),
        關鍵字命中篇數=('has_geo_keyword', 'sum'),
        Top10命中篇數=('has_top10_keyword', 'sum'),
    ).reset_index()
    period_stats['關鍵字命中率(%)'] = (period_stats['關鍵字命中篇數'] / period_stats['新聞數量'] * 100).round(2)
    period_stats = period_stats.sort_values('period')

    # 版面統計
    cat_stats = df.groupby(['period', 'category']).size().reset_index(name='新聞數量')
    cat_stats = cat_stats.sort_values(['period', 'category'])

    # 匹配片段
    snippet_df = df[df['has_geo_keyword'] == True][['date', 'category', 'title', 'matched_keywords', 'snippets']]

    # 摘要
    summary = {
        "指標": ["查詢模式", "時間粒度", "時間範圍", "篩選後新聞總量", "關鍵字命中篇數", "Top10命中篇數"],
        "數值": [
            config['mode'], gran,
            f"{config.get('date_start') or '最早'} ~ {config.get('date_end') or '最新'}",
            len(df), int(df['has_geo_keyword'].sum()), int(df['has_top10_keyword'].sum())
        ]
    }

    def _save(fn):
        with pd.ExcelWriter(fn, engine='openpyxl') as writer:
            period_stats.to_excel(writer, sheet_name=f'{gran}統計', index=False)
            cat_stats.to_excel(writer, sheet_name='版面統計', index=False)
            snippet_df.head(10000).to_excel(writer, sheet_name='匹配片段摘錄', index=False)
            pd.DataFrame(summary).to_excel(writer, sheet_name='摘要', index=False)

    try:
        _save(filename)
        print(f"[OK] Excel 已儲存: {filename}")
    except PermissionError:
        fallback = f"{prefix}_{int(time.time())}.xlsx"
        print(f"[警告] 檔案被佔用，改存為: {fallback}")
        _save(fallback)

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

    # 1. 匯出為 Parquet
    parquet_filename = f"NTPU_News_Hierarchical_{len(selected_folders)}months.parquet"
    df.to_parquet(parquet_filename, index=False, engine='pyarrow')
    print(f"[OK] Parquet 已匯出至: {parquet_filename}")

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

    # 3. Unique category 統計
    unique_categories = sorted(df['category'].unique().tolist())
    num_unique_categories = len(unique_categories)
    print(f"[*] 共有 {num_unique_categories} 種不重複的版面 (category)。")

    cat_summary = df.groupby('category').agg(
        新聞數量=('id', 'count'),
        關鍵字命中篇數=('has_geo_keyword', 'sum'),
        Top10命中篇數=('has_top10_keyword', 'sum'),
    ).reset_index()
    cat_summary = cat_summary.sort_values('新聞數量', ascending=False)
    cat_summary['佔比(%)'] = (cat_summary['新聞數量'] / len(df) * 100).round(2)

    # 4. 匯出至 Excel
    output_filename = f"NTPU_News_Analysis_{len(selected_folders)}months.xlsx"
    elapsed = time.time() - start_time
    summary_data = {
        "指標": ["處理資料夾數", "總新聞量", "不重複版面數(Unique Categories)", "命中全部關鍵字篇數", "命中Top10關鍵字篇數", "總執行時間 (秒)"],
        "數值": [
            len(selected_folders), len(df), num_unique_categories, df['has_geo_keyword'].sum(), df['has_top10_keyword'].sum(), f"{elapsed:.1f}"
        ]
    }

    def save_excel(filename):
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            daily_stats.to_excel(writer, sheet_name='每日統計', index=False)
            category_stats.to_excel(writer, sheet_name='版面(Category)統計', index=False)
            cat_summary.to_excel(writer, sheet_name='Unique版面總覽', index=False)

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
    parser.add_argument("--batch", action="store_true", help="批次模式（原始行為，不進入互動選單）")

    args = parser.parse_args()
    base_dir = os.path.abspath(args.base_dir)
    num_months = 9999 if args.all else args.months

    if args.batch:
        # ---- 原始批次模式 ----
        print("-" * 50)
        print(" 聯合報新聞解析器（批次模式）")
        print("-" * 50)
        run_pipeline(base_dir, num_months, args.keyword_file)
    else:
        # ---- 互動式查詢模式 ----
        print("-" * 50)
        print(" 聯合報新聞解析器（互動式查詢）")
        print("-" * 50)

        # Step 1: 解析全部資料
        all_data = run_pipeline(base_dir, num_months, args.keyword_file)
        if not all_data:
            return

        df = pd.DataFrame(all_data)
        all_keywords, _ = load_keywords(args.keyword_file)
        all_categories = sorted(df['category'].unique().tolist())

        # Step 2: 互動選單
        config = interactive_menu(all_keywords, all_categories)

        # Step 3: 篩選
        filtered = filter_data(df, config)
        if filtered.empty:
            return

        # Step 4: 聚合
        filtered = aggregate_by_granularity(filtered, config['granularity'])

        # Step 5: 輸出
        if config['output'] in ('chart', 'both'):
            generate_charts(filtered, config)
        if config['output'] in ('excel', 'both'):
            export_interactive_excel(filtered, config)

        print("\n[完成] 所有輸出已產生。")

if __name__ == "__main__":
    if sys.platform == "win32" and hasattr(sys.stdout, "buffer"):
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    main()