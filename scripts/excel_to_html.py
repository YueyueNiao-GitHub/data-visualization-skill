#!/usr/bin/env python3
"""
excel_to_html.py  v3.2
Excel/CSV → 精美交互式 HTML 数据看板（Chart.js，中文界面）
+ 可选：上传 Docs 并返回链接

渲染引擎：Chart.js 4.4.0（CDN，自包含）+ SVG 自绘（漏斗图）
图表决策：chart_recommendation.py 三步决策树（17种图表，批次B另10种降级）

用法：
    python3 excel_to_html.py data.xlsx output.html
    python3 excel_to_html.py data.xlsx output.html --theme electric-studio
    python3 excel_to_html.py data.xlsx output.html --theme bold-signal --title "销售看板" --upload-docs

主题（13种）:
    浅色: enterprise-design, light-business, notebook-tabs,
          pastel-geometry, swiss-modern, paper-ink, vintage-editorial, split-pastel
    深色: electric-studio, bold-signal, creative-voltage,
          dark-botanical, neon-cyber, terminal-green
"""

import argparse
import json
import sys
import subprocess
from pathlib import Path
from datetime import datetime

try:
    import pandas as pd
except ImportError:
    print("Error: 未安装 pandas。请运行: pip install pandas openpyxl")
    sys.exit(1)

# ─── 引入智能图表决策引擎 ──────────────────────────────────────────────────────
_SCRIPT_DIR = Path(__file__).parent
sys.path.insert(0, str(_SCRIPT_DIR))
try:
    from chart_recommendation import recommend_chart_types
    _CHART_RECOMMENDATION_AVAILABLE = True
except ImportError:
    _CHART_RECOMMENDATION_AVAILABLE = False


# ─── 主题定义 ──────────────────────────────────────────────────────────────────

THEMES = {
    "electric-studio": {
        "font_url": "https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;800&display=swap",
        "vars": """
            --bg: #0a0a0a; --surface: rgba(255,255,255,0.04);
            --border: rgba(255,255,255,0.08); --accent: #4361ee;
            --text: #ffffff; --text-dim: rgba(255,255,255,0.65);
            --font: 'Manrope', sans-serif;
            --kpi-bg: rgba(255,255,255,0.05); --kpi-border: rgba(255,255,255,0.1);
        """,
        "bg_effect": "background: linear-gradient(135deg, #0a0a0a 0%, #111827 100%);",
        "chart_colors": ["#4361ee","#70AD47","#ED7D31","#FF5722","#00B4D8","#c77dff"],
    },
    "bold-signal": {
        "font_url": "https://fonts.googleapis.com/css2?family=Archivo+Black&family=Space+Grotesk:wght@400;500&display=swap",
        "vars": """
            --bg: #1a1a1a; --surface: rgba(255,255,255,0.04);
            --border: rgba(255,255,255,0.08); --accent: #FF5722;
            --text: #ffffff; --text-dim: rgba(255,255,255,0.6);
            --font: 'Space Grotesk', sans-serif;
            --kpi-bg: rgba(255,255,255,0.05); --kpi-border: rgba(255,255,255,0.1);
        """,
        "bg_effect": "background: linear-gradient(135deg, #1a1a1a 0%, #2d2d2d 50%, #1a1a1a 100%);",
        "chart_colors": ["#FF5722","#FFC107","#ffffff","#F44336","#FF9800","#FFEB3B"],
    },
    "creative-voltage": {
        "font_url": "https://fonts.googleapis.com/css2?family=Syne:wght@700;800&family=Space+Mono:wght@400;700&display=swap",
        "vars": """
            --bg: #0a0f1c; --surface: rgba(0,102,255,0.15);
            --border: rgba(0,102,255,0.3); --accent: #d4ff00;
            --text: #ffffff; --text-dim: rgba(255,255,255,0.7);
            --font: 'Syne', sans-serif;
            --kpi-bg: rgba(0,102,255,0.2); --kpi-border: rgba(212,255,0,0.3);
        """,
        "bg_effect": "background: linear-gradient(135deg, #0a0f1c 0%, #0d1b4b 100%);",
        "chart_colors": ["#d4ff00","#0066ff","#ff6b35","#00ffcc","#ff00aa","#ffffff"],
    },
    "dark-botanical": {
        "font_url": "https://fonts.googleapis.com/css2?family=Cormorant:ital,wght@0,400;0,600;1,400&family=IBM+Plex+Sans:wght@300;400&display=swap",
        "vars": """
            --bg: #0f0f0f; --surface: rgba(255,255,255,0.03);
            --border: rgba(232,228,223,0.1); --accent: #d4a574;
            --text: #e8e4df; --text-dim: #9a9590;
            --font: 'IBM Plex Sans', sans-serif;
            --kpi-bg: rgba(212,165,116,0.08); --kpi-border: rgba(212,165,116,0.2);
        """,
        "bg_effect": "background: radial-gradient(ellipse at 20% 50%, rgba(212,165,116,0.05) 0%, #0f0f0f 70%);",
        "chart_colors": ["#d4a574","#e8b4b8","#c9b896","#9a9590","#7c6b5a","#b5c4a0"],
    },
    "notebook-tabs": {
        "font_url": "https://fonts.googleapis.com/css2?family=Bodoni+Moda:wght@400;700&family=DM+Sans:wght@400;500&display=swap",
        "vars": """
            --bg: #2d2d2d; --surface: #faf9f7;
            --border: #e0ddd8; --accent: #98d4bb;
            --text: #1a1a1a; --text-dim: #666;
            --font: 'DM Sans', sans-serif;
            --kpi-bg: #ffffff; --kpi-border: #e0ddd8;
        """,
        "bg_effect": "background: #2d2d2d;",
        "chart_colors": ["#98d4bb","#c7b8ea","#f4b8c5","#a8d8ea","#ffe6a7","#ff9f9f"],
        "light": True,
    },
    "pastel-geometry": {
        "font_url": "https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;700;800&display=swap",
        "vars": """
            --bg: #c8d9e6; --surface: #faf9f7;
            --border: rgba(0,0,0,0.08); --accent: #9b8dc4;
            --text: #1a1a1a; --text-dim: #555;
            --font: 'Plus Jakarta Sans', sans-serif;
            --kpi-bg: #ffffff; --kpi-border: rgba(0,0,0,0.06);
        """,
        "bg_effect": "background: #c8d9e6;",
        "chart_colors": ["#f0b4d4","#a8d4c4","#9b8dc4","#7c6aad","#f0c4a4","#a4d4f0"],
        "light": True,
    },
    "neon-cyber": {
        "font_url": "",
        "font_extra": '<link href="https://api.fontshare.com/v2/css?f[]=clash-display@700,800&display=swap" rel="stylesheet">',
        "vars": """
            --bg: #0a0f1c; --surface: rgba(0,255,204,0.05);
            --border: rgba(0,255,204,0.2); --accent: #00ffcc;
            --text: #e0f7ff; --text-dim: rgba(224,247,255,0.6);
            --font: 'Clash Display', 'Syne', sans-serif;
            --kpi-bg: rgba(0,255,204,0.08); --kpi-border: rgba(0,255,204,0.25);
        """,
        "bg_effect": "background: linear-gradient(135deg, #0a0f1c 0%, #080d18 100%);",
        "chart_colors": ["#00ffcc","#ff00aa","#4d7fff","#ffcc00","#ff6b35","#b380ff"],
    },
    "terminal-green": {
        "font_url": "https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;700&display=swap",
        "vars": """
            --bg: #0d1117; --surface: rgba(57,211,83,0.05);
            --border: rgba(57,211,83,0.15); --accent: #39d353;
            --text: #c9d1d9; --text-dim: #6e7681;
            --font: 'JetBrains Mono', monospace;
            --kpi-bg: rgba(57,211,83,0.06); --kpi-border: rgba(57,211,83,0.2);
        """,
        "bg_effect": "background: #0d1117;",
        "chart_colors": ["#39d353","#00ff88","#64b5f6","#ff7043","#ffd54f","#ab47bc"],
    },
    "swiss-modern": {
        "font_url": "https://fonts.googleapis.com/css2?family=Archivo:wght@400;800&family=Nunito:wght@400;600&display=swap",
        "vars": """
            --bg: #ffffff; --surface: #f5f5f5;
            --border: #000000; --accent: #ff3300;
            --text: #000000; --text-dim: #444;
            --font: 'Nunito', sans-serif;
            --kpi-bg: #f5f5f5; --kpi-border: #000000;
        """,
        "bg_effect": "background: #ffffff;",
        "chart_colors": ["#ff3300","#000000","#444","#888","#aaa","#ddd"],
        "light": True,
    },
    "paper-ink": {
        "font_url": "https://fonts.googleapis.com/css2?family=Cormorant+Garamond:ital,wght@0,400;0,600;1,400&family=Source+Serif+4:wght@300;400&display=swap",
        "vars": """
            --bg: #faf9f7; --surface: #f0ede8;
            --border: rgba(26,26,26,0.15); --accent: #c41e3a;
            --text: #1a1a1a; --text-dim: #555;
            --font: 'Source Serif 4', serif;
            --kpi-bg: #f0ede8; --kpi-border: rgba(26,26,26,0.15);
        """,
        "bg_effect": "background: #faf9f7;",
        "chart_colors": ["#c41e3a","#1a1a1a","#555","#8b7355","#a4634a","#6b4226"],
        "light": True,
    },
    "vintage-editorial": {
        "font_url": "https://fonts.googleapis.com/css2?family=Fraunces:wght@700;900&family=Work+Sans:wght@400;500&display=swap",
        "vars": """
            --bg: #f5f3ee; --surface: #ffffff;
            --border: rgba(26,26,26,0.12); --accent: #b5451b;
            --text: #1a1a1a; --text-dim: #555;
            --font: 'Work Sans', sans-serif;
            --kpi-bg: #ffffff; --kpi-border: rgba(26,26,26,0.12);
        """,
        "bg_effect": "background: #f5f3ee;",
        "chart_colors": ["#b5451b","#1a1a1a","#888","#c4a882","#7a5c38","#d4b896"],
        "light": True,
    },
    "split-pastel": {
        "font_url": "https://fonts.googleapis.com/css2?family=Outfit:wght@400;500;700;800&display=swap",
        "vars": """
            --bg: #f5e6dc; --surface: #ffffff;
            --border: rgba(0,0,0,0.08); --accent: #9b8dc4;
            --text: #1a1a1a; --text-dim: #555;
            --font: 'Outfit', sans-serif;
            --kpi-bg: #ffffff; --kpi-border: rgba(0,0,0,0.08);
        """,
        "bg_effect": "background: linear-gradient(to right, #f5e6dc 50%, #e4dff0 50%);",
        "chart_colors": ["#9b8dc4","#f5a5c8","#7ec8a4","#f5c56a","#7ab4d8","#f57b5a"],
        "light": True,
    },
    # ── 企业设计主题（EA 008 设计系统，第一推荐） ─────────────────────────────
    "enterprise-design": {
        "font_url": "https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap",
        "vars": """
            --bg: #f5f7fa; --surface: #ffffff;
            --border: rgba(31,35,41,0.12); --accent: #207EFA;
            --text: #1f2329; --text-dim: #646a73;
            --font: 'Inter', 'PingFang SC', 'Hiragino Sans GB', sans-serif;
            --kpi-bg: #ffffff; --kpi-border: rgba(31,35,41,0.12);
        """,
        "bg_effect": "background: #f5f7fa;",
        # EA 008 / 业务组件 / 数据图表 — 9 种 SeriesColor
        "chart_colors": ["#207EFA","#00C853","#FF6B35","#9C27B0","#FF9800",
                         "#00BCD4","#F44336","#795548","#607D8B"],
        "light": True,
    },
    # ── 商务简约（浅色，通用汇报） ────────────────────────────────────────────
    "light-business": {
        "font_url": "https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap",
        "vars": """
            --bg: #f5f7fa; --surface: #ffffff;
            --border: rgba(0,0,0,0.08); --accent: #2563eb;
            --text: #1e293b; --text-dim: #64748b;
            --font: 'Inter', sans-serif;
            --kpi-bg: #ffffff; --kpi-border: rgba(0,0,0,0.08);
        """,
        "bg_effect": "background: #f5f7fa;",
        "chart_colors": ["#2563eb","#10b981","#f59e0b","#ef4444","#8b5cf6",
                         "#06b6d4","#84cc16","#f97316","#ec4899","#6366f1"],
        "light": True,
    },
}


# ─── 数据分析 ──────────────────────────────────────────────────────────────────

def _detect_chart_type(df, cat_col, num_col):
    """
    对单个 (cat_col × num_col) 组合，通过规则+决策引擎选出最优图表类型。
    支持全部批次A图表类型。
    """
    grouped = df.groupby(cat_col)[num_col].sum().sort_values(ascending=False).head(12)
    labels  = [str(x) for x in grouped.index.tolist()]
    values  = grouped.values.tolist()
    n_cats  = len(labels)
    cat_lower = cat_col.lower()
    num_lower = num_col.lower()

    # ── STEP 1：特殊结构关键词优先 ──────────────────────────────────────────────
    if any(k in cat_lower for k in ['funnel', '转化', '阶段', 'stage', 'step']):
        return 'funnel'
    if any(k in cat_lower for k in ['source', 'target', 'from', 'to', '来源', '去向']):
        return 'sankey'
    if any(k in cat_lower or k in num_lower for k in ['waterfall', '瀑布']):
        return 'waterfall'

    # ── STEP 2：时间序列 → line（多列时间序列由 analyze_dataframe 单独处理）─────
    time_kw = ['date', 'time', 'month', 'year', 'day', 'week', 'quarter',
               '日期', '时间', '月份', '年份', '月', '年', '季', '周']
    if any(k in cat_lower for k in time_kw):
        return 'line'

    # ── STEP 3：正负混合 → 差值图（diverging bar）────────────────────────────
    has_positive = any(v > 0 for v in values)
    has_negative = any(v < 0 for v in values)
    if has_positive and has_negative:
        return 'bar-diff'

    # ── STEP 4：分布/统计关键词 → 直方图 ─────────────────────────────────────
    if any(k in num_lower for k in ['分布', 'dist', 'hist', 'freq', '频', '区间']):
        return 'histogram'

    # ── STEP 5：雷达图关键词 ──────────────────────────────────────────────────
    if any(k in num_lower for k in ['score', 'rating', '评分', '能力', 'performance', 'index', '指数']):
        if n_cats >= 3:
            return 'radar'

    # ── STEP 6：类别数 → 决定形状 ────────────────────────────────────────────
    all_positive = all(v >= 0 for v in values)
    if n_cats <= 3 and all_positive:
        return 'doughnut'
    elif n_cats <= 6 and all_positive:
        return 'doughnut'
    elif n_cats <= 12:
        return 'horizontalBar'
    else:
        # >12 类别：尝试调用决策引擎
        if _CHART_RECOMMENDATION_AVAILABLE:
            data_context = {'labels': labels, 'values': values,
                            'x_col': cat_col, 'y_col': num_col, 'data_structure': 'flat'}
            result = recommend_chart_types(data_context)
            if result and result.get('primary'):
                return result['primary']['type']
        return 'bar'


def _build_multi_series_chart(df, time_col, numeric_cols, chart_type):
    """
    将宽表（1时间列 + N数值列）转为 multi_datasets 结构，供多系列图表使用。
    返回 chart dict。
    """
    try:
        df_ts = df.sort_values(time_col)
        pivot = df_ts.groupby(time_col)[numeric_cols].sum()
        labels = [str(x) for x in pivot.index.tolist()]
        multi_datasets = [
            {'label': col, 'values': [float(v) for v in pivot[col].tolist()]}
            for col in numeric_cols
        ]
        title = ' / '.join(numeric_cols[:3]) + (' ...' if len(numeric_cols) > 3 else '')
        return {
            'title': f'{title} 趋势（{time_col}）',
            'type': chart_type,
            'labels': labels,
            'values': multi_datasets[0]['values'],  # 兼容单系列回退
            'multi_datasets': multi_datasets,
            'x_label': time_col,
            'y_label': title,
        }
    except Exception:
        return None


def _build_histogram_chart(df, num_col):
    """对单个连续数值列做 Sturges 分箱，返回 chart dict。"""
    try:
        import math
        data = df[num_col].dropna().tolist()
        if len(data) < 4:
            return None
        n_bins = max(5, min(20, int(math.ceil(1 + 3.322 * math.log10(len(data))))))
        min_v, max_v = min(data), max(data)
        bin_w = (max_v - min_v) / n_bins if max_v > min_v else 1
        bins = [min_v + i * bin_w for i in range(n_bins + 1)]
        counts = [0] * n_bins
        for v in data:
            idx = min(int((v - min_v) / bin_w), n_bins - 1)
            counts[idx] += 1
        fmt = lambda x: f'{x:.1f}' if x != int(x) else str(int(x))
        bin_labels = [f'{fmt(bins[i])}~{fmt(bins[i+1])}' for i in range(n_bins)]
        return {
            'title': f'{num_col} 频率分布',
            'type': 'histogram',
            'labels': bin_labels,
            'values': counts,
            'y_label': '频数',
        }
    except Exception:
        return None


def analyze_dataframe(df):
    """从 DataFrame 提取 KPI 和图表数据（使用智能图表决策引擎）"""
    analysis = {
        "shape": df.shape,
        "columns": list(df.columns),
        "dtypes": df.dtypes.astype(str).to_dict(),
        "kpis": [],
        "charts": [],
        "table_data": None,
        "raw_data": df,
    }

    numeric_cols  = df.select_dtypes(include='number').columns.tolist()
    category_cols = df.select_dtypes(exclude='number').columns.tolist()

    # KPI：数值列汇总统计
    for col in numeric_cols[:6]:
        total = df[col].sum()
        mean  = df[col].mean()
        analysis["kpis"].append({
            "label": col,
            "value": total,
            "subtitle": f"均值 {mean:,.1f}",
            "is_percent": any(k in col.lower() for k in ['%', 'rate', 'ratio', '率', '比', 'pct']),
        })

    time_kw = ['date', 'time', 'month', 'year', 'day', 'week', 'quarter',
               '日期', '时间', '月份', '年份', '月', '年', '季', '周']

    # ── STEP 1：时间序列图表（最高优先级）────────────────────────────────────────
    for col in df.columns:
        col_lower = col.lower()
        if not any(k in col_lower for k in time_kw):
            continue
        try:
            n_points = df[col].nunique()
            # 多数值列：选堆叠面积 / 分组折线 / 混合图
            if len(numeric_cols) >= 2:
                # 量纲差异检测：各数值列最大值之间的比值 ≥ 100 → 混合图
                col_maxes = []
                for nc in numeric_cols[:4]:
                    vals = df[nc].dropna()
                    if len(vals) > 0:
                        col_maxes.append(abs(vals).max())
                max_ratio = max(col_maxes) / max(min(col_maxes), 1e-9) if col_maxes else 1
                if max_ratio >= 100 and len(numeric_cols) >= 2:
                    chart_type = 'mixed'
                elif n_points <= 3:
                    chart_type = 'groupedBar'
                else:
                    chart_type = 'stackedArea' if len(numeric_cols) >= 3 else 'groupedLine'
                c = _build_multi_series_chart(df, col, numeric_cols[:4], chart_type)
                if c:
                    analysis["charts"].append(c)
            else:
                # 单数值列时间序列
                for num_col in numeric_cols[:2]:
                    df_ts = df.sort_values(col)
                    ts_data = df_ts.groupby(col)[num_col].sum()
                    n_pts = len(ts_data)
                    if _CHART_RECOMMENDATION_AVAILABLE:
                        data_context = {'labels': [str(x) for x in ts_data.index.tolist()],
                                        'values': ts_data.values.tolist(),
                                        'x_col': col, 'y_col': num_col, 'data_structure': 'flat'}
                        rec = recommend_chart_types(data_context)
                        chart_type = rec['primary']['type'] if rec and rec.get('primary') else 'line'
                    else:
                        chart_type = 'bar' if n_pts <= 3 else 'line'
                    analysis["charts"].append({
                        "title": f"{num_col} 趋势（{col}）",
                        "type": chart_type,
                        "labels": [str(x) for x in ts_data.index.tolist()],
                        "values": ts_data.values.tolist(),
                        "x_label": col,
                        "y_label": num_col,
                    })
        except Exception:
            pass

    # ── STEP 2：纯数值数据（无类别列）→ 直方图 / 散点图 / 气泡图 ──────────────────
    if not category_cols:
        if len(numeric_cols) >= 2:
            chart_type = 'scatter' if len(numeric_cols) == 2 else 'bubble'
            analysis["charts"].append({
                "title": f"数值关系（{' × '.join(numeric_cols[:3])}）",
                "type": chart_type,
                "labels": [str(x) for x in df[numeric_cols[0]].tolist()[:50]],
                "values": df[numeric_cols[1]].tolist()[:50],
                "values2": df[numeric_cols[2]].tolist()[:50] if len(numeric_cols) > 2 else None,
                "x_label": numeric_cols[0],
                "y_label": numeric_cols[1],
            })
        elif len(numeric_cols) == 1:
            c = _build_histogram_chart(df, numeric_cols[0])
            if c:
                analysis["charts"].append(c)

    # ── STEP 3：类别列 × 多数值列 → 分组柱 / 雷达 / 堆叠柱 / 蝴蝶图 ────────────
    for cat_col in category_cols[:2]:
        n_cats = df[cat_col].nunique()
        if len(numeric_cols) >= 2:   # 2个及以上数值列 → 多系列图表

            # 蝴蝶图：恰好 2 个数值列，且列名含双向对称关键词
            if len(numeric_cols) == 2:
                butterfly_kw = ['男', '女', 'male', 'female', '男性', '女性',
                                 'left', 'right', 'before', 'after', '前', '后',
                                 'a组', 'b组', 'group_a', 'group_b', '正向', '负向']
                col_names_lower = ' '.join(nc.lower() for nc in numeric_cols)
                is_butterfly = any(k in col_names_lower for k in butterfly_kw)
                if is_butterfly:
                    pivot = df.groupby(cat_col)[numeric_cols[:2]].sum()
                    labels = [str(x) for x in pivot.index.tolist()]
                    multi_datasets = [
                        {'label': nc, 'values': [float(v) for v in pivot[nc].tolist()]}
                        for nc in numeric_cols[:2]
                    ]
                    analysis["charts"].append({
                        "title": f"{numeric_cols[0]} vs {numeric_cols[1]}",
                        "type": "butterfly",
                        "labels": labels,
                        "values": multi_datasets[0]['values'],
                        "multi_datasets": multi_datasets,
                        "x_label": cat_col,
                        "y_label": f"{numeric_cols[0]} / {numeric_cols[1]}",
                    })
                    continue

            # 多数值列：检查是否适合雷达图
            score_kw = ['score', 'rating', '评分', '能力', 'performance', 'index', '指数']
            is_score = any(any(k in nc.lower() for k in score_kw) for nc in numeric_cols)
            if is_score and n_cats <= 6:
                # 雷达图：每行一个 dataset，每列一个雷达轴
                radar_data = []
                for _, row in df.iterrows():
                    cat_val = str(row[cat_col])
                    vals = [float(row[nc]) if pd.notna(row[nc]) else 0 for nc in numeric_cols[:8]]
                    radar_data.append({'label': cat_val, 'values': vals})
                if radar_data:
                    analysis["charts"].append({
                        "title": f"{cat_col} 多维评估",
                        "type": "radar",
                        "labels": [rd['label'] for rd in radar_data],
                        "values": radar_data[0]['values'],
                        "multi_datasets": radar_data,
                        "radar_labels": numeric_cols[:8],
                        "x_label": cat_col,
                        "y_label": "评分",
                    })
                continue

            # 分组柱状图（多系列）
            pivot = df.groupby(cat_col)[numeric_cols[:4]].sum()
            labels = [str(x) for x in pivot.index.tolist()]
            multi_datasets = [
                {'label': nc, 'values': [float(v) for v in pivot[nc].tolist()]}
                for nc in numeric_cols[:4]
            ]
            analysis["charts"].append({
                "title": f"{cat_col} 多指标对比",
                "type": "groupedBar",
                "labels": labels,
                "values": multi_datasets[0]['values'],
                "multi_datasets": multi_datasets,
                "x_label": cat_col,
                "y_label": " / ".join(numeric_cols[:4]),
            })

        elif len(numeric_cols) == 1:
            # 单值列：走决策引擎
            grouped = df.groupby(cat_col)[numeric_cols[0]].sum().sort_values(ascending=False).head(12)
            labels = [str(x) for x in grouped.index.tolist()]
            values = grouped.values.tolist()
            chart_type = _detect_chart_type(df, cat_col, numeric_cols[0])
            # 直方图：无类别列时才做，这里跳过
            if chart_type == 'histogram':
                chart_type = 'horizontalBar'
            analysis["charts"].append({
                "title": f"{numeric_cols[0]} 按 {cat_col} 分布",
                "type": chart_type,
                "labels": labels,
                "values": values,
                "x_label": cat_col,
                "y_label": numeric_cols[0],
            })

    # 表格预览（最多 20 行，8 列）
    display_df = df.head(20).iloc[:, :8]
    analysis["table_data"] = {
        "headers": display_df.columns.tolist(),
        "rows": [[str(v) if str(v) != 'nan' else '-' for v in row]
                 for row in display_df.values.tolist()],
        "total_rows": len(df),
    }

    return analysis


# ─── HTML 生成 ────────────────────────────────────────────────────────────────

def _render_chart_js(chart_id, chart, colors):
    """
    根据图表类型生成对应的 Chart.js 初始化代码（含 SVG 自绘）。

    Chart.js 支持：
      line / area / doughnut / pie / horizontalBar / stackedBar / scatter /
      bubble / radar / stackedArea / groupedBar / groupedLine / mixed /
      waterfall / butterfly / histogram / bar-diff

    SVG 自绘（返回 HTML 字符串而非 JS）：
      funnel / heatmap / boxplot

    ECharts 专属（批次B，目前降级为 bar）：
      treemap / sunburst / sankey / gauge / polar / wordcloud / gantt / violin
    """
    c_type = chart["type"]
    c_color = colors[0]
    labels_json = json.dumps(chart['labels'])
    values_json = json.dumps(chart['values'])
    y_label = chart.get('y_label', '')
    n = len(chart['labels'])
    bg_colors = json.dumps([colors[j % len(colors)] for j in range(n)])

    # ── 折线图 ────────────────────────────────────────────────────────────────
    if c_type == "line":
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'line',
        data: {{
            labels: {labels_json},
            datasets: [{{ label: '{y_label}',
                data: {values_json},
                borderColor: '{c_color}', backgroundColor: '{c_color}20',
                fill: false, tension: 0.4, pointRadius: 4, pointHoverRadius: 7 }}]
        }},
        options: {{ responsive:true, maintainAspectRatio:false,
            plugins:{{ legend:{{display:false}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ x:{{grid:{{display:false}}}}, y:{{grid:{{color: GRID_COLOR}}}} }}
        }}
    }});"""

    # ── 面积图 ────────────────────────────────────────────────────────────────
    elif c_type == "area":
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'line',
        data: {{
            labels: {labels_json},
            datasets: [{{ label: '{y_label}',
                data: {values_json},
                borderColor: '{c_color}', backgroundColor: '{c_color}33',
                fill: true, tension: 0.4, pointRadius: 3, pointHoverRadius: 6 }}]
        }},
        options: {{ responsive:true, maintainAspectRatio:false,
            plugins:{{ legend:{{display:false}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ x:{{grid:{{display:false}}}}, y:{{grid:{{color: GRID_COLOR}}}} }}
        }}
    }});"""

    # ── 堆叠面积图（多系列，时间+构成） ──────────────────────────────────────
    elif c_type in ("stackedArea", "area-stacked"):
        multi = chart.get('multi_datasets')  # [{label, values}, ...]
        if multi:
            ds_parts = []
            for di, ds in enumerate(multi):
                c = colors[di % len(colors)]
                ds_parts.append(
                    f'{{label:{json.dumps(ds["label"])},data:{json.dumps(ds["values"])},'
                    f'borderColor:"{c}",backgroundColor:"{c}4d",'
                    f'fill:true,tension:0.4,pointRadius:3,borderWidth:2}}'
                )
            datasets_str = ','.join(ds_parts)
        else:
            datasets_str = (f'{{label:{json.dumps(y_label)},data:{values_json},'
                            f'borderColor:"{c_color}",backgroundColor:"{c_color}4d",'
                            f'fill:true,tension:0.4,pointRadius:3,borderWidth:2}}')
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'line',
        data: {{ labels: {labels_json}, datasets: [{datasets_str}] }},
        options: {{ responsive:true, maintainAspectRatio:false,
            plugins:{{ legend:{{display:true}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ x:{{grid:{{display:false}}}}, y:{{stacked:true, grid:{{color: GRID_COLOR}}}} }}
        }}
    }});"""

    # ── 分组折线图（多系列，每个类别一条线） ─────────────────────────────────
    elif c_type in ("groupedLine", "groupedLineLong"):
        multi = chart.get('multi_datasets')
        if multi:
            ds_parts = []
            for di, ds in enumerate(multi):
                c = colors[di % len(colors)]
                ds_parts.append(
                    f'{{label:{json.dumps(ds["label"])},data:{json.dumps(ds["values"])},'
                    f'borderColor:"{c}",backgroundColor:"{c}20",'
                    f'fill:false,tension:0.4,pointRadius:4,borderWidth:2}}'
                )
            datasets_str = ','.join(ds_parts)
        else:
            datasets_str = (f'{{label:{json.dumps(y_label)},data:{values_json},'
                            f'borderColor:"{c_color}",backgroundColor:"{c_color}20",'
                            f'fill:false,tension:0.4,pointRadius:4,borderWidth:2}}')
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'line',
        data: {{ labels: {labels_json}, datasets: [{datasets_str}] }},
        options: {{ responsive:true, maintainAspectRatio:false,
            plugins:{{ legend:{{display:true}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ x:{{grid:{{display:false}}}}, y:{{grid:{{color: GRID_COLOR}}}} }}
        }}
    }});"""

    # ── 分组柱状图（多系列并排） ──────────────────────────────────────────────
    elif c_type in ("groupedBar", "bar-grouped"):
        multi = chart.get('multi_datasets')
        if multi:
            ds_parts = []
            for di, ds in enumerate(multi):
                c = colors[di % len(colors)]
                ds_parts.append(
                    f'{{label:{json.dumps(ds["label"])},data:{json.dumps(ds["values"])},'
                    f'backgroundColor:"{c}",borderRadius:4,borderSkipped:false}}'
                )
            datasets_str = ','.join(ds_parts)
        else:
            datasets_str = (f'{{label:{json.dumps(y_label)},data:{values_json},'
                            f'backgroundColor:{bg_colors},borderRadius:4,borderSkipped:false}}')
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bar',
        data: {{ labels: {labels_json}, datasets: [{datasets_str}] }},
        options: {{ responsive:true, maintainAspectRatio:false,
            plugins:{{ legend:{{display:true}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ x:{{grid:{{display:false}}}}, y:{{grid:{{color: GRID_COLOR}}}} }}
        }}
    }});"""

    # ── 混合图/双轴图（折线 + 柱状，量纲差异大） ─────────────────────────────
    elif c_type == "mixed":
        multi = chart.get('multi_datasets')
        if multi and len(multi) >= 2:
            c0, c1 = colors[0], colors[1]
            # 第一个系列→柱，其余→折线
            ds_parts = []
            for di, ds in enumerate(multi):
                c = colors[di % len(colors)]
                if di == 0:
                    ds_parts.append(
                        f'{{type:"bar",label:{json.dumps(ds["label"])},data:{json.dumps(ds["values"])},'
                        f'backgroundColor:"{c}99",borderRadius:4,yAxisID:"y"}}'
                    )
                else:
                    ds_parts.append(
                        f'{{type:"line",label:{json.dumps(ds["label"])},data:{json.dumps(ds["values"])},'
                        f'borderColor:"{c}",backgroundColor:"{c}20",'
                        f'fill:false,tension:0.4,pointRadius:4,yAxisID:"y1"}}'
                    )
            datasets_str = ','.join(ds_parts)
        else:
            # 单系列降级为柱状图
            datasets_str = (f'{{type:"bar",label:{json.dumps(y_label)},data:{values_json},'
                            f'backgroundColor:{bg_colors},borderRadius:4}}')
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bar',
        data: {{ labels: {labels_json}, datasets: [{datasets_str}] }},
        options: {{ responsive:true, maintainAspectRatio:false,
            plugins:{{ legend:{{display:true}}, tooltip: TOOLTIP_STYLE }},
            scales:{{
                x:{{grid:{{display:false}}}},
                y:{{grid:{{color: GRID_COLOR}},position:'left'}},
                y1:{{grid:{{display:false}},position:'right',ticks:{{color:'{colors[1] if len(colors)>1 else colors[0]}' }}}}
            }}
        }}
    }});"""

    # ── 雷达图 ────────────────────────────────────────────────────────────────
    elif c_type == "radar":
        multi = chart.get('multi_datasets')
        if multi:
            ds_parts = []
            for di, ds in enumerate(multi):
                c = colors[di % len(colors)]
                ds_parts.append(
                    f'{{label:{json.dumps(ds["label"])},data:{json.dumps(ds["values"])},'
                    f'borderColor:"{c}",backgroundColor:"{c}33",'
                    f'pointRadius:4,borderWidth:2,pointHoverRadius:6}}'
                )
            datasets_str = ','.join(ds_parts)
            radar_labels = chart.get('radar_labels', chart['labels'])
        else:
            datasets_str = (f'{{label:{json.dumps(y_label)},data:{values_json},'
                            f'borderColor:"{c_color}",backgroundColor:"{c_color}33",'
                            f'pointRadius:4,borderWidth:2}}')
            radar_labels = chart['labels']
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'radar',
        data: {{ labels: {json.dumps(radar_labels)}, datasets: [{datasets_str}] }},
        options: {{ responsive:true, maintainAspectRatio:false,
            plugins:{{ legend:{{display:true}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ r:{{grid:{{color: GRID_COLOR}},
                pointLabels:{{color:'rgba(200,210,220,0.8)',font:{{size:12}}}},
                ticks:{{display:false}}}} }}
        }}
    }});"""

    # ── 直方图（将连续值分箱后用柱状图展示） ─────────────────────────────────
    elif c_type == "histogram":
        # labels 已是分箱区间字符串，values 是频数
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bar',
        data: {{
            labels: {labels_json},
            datasets: [{{ label: '{y_label}',
                data: {values_json},
                backgroundColor: '{c_color}aa',
                borderColor: '{c_color}',
                borderWidth: 1,
                borderRadius: 2,
                borderSkipped: false,
                barPercentage: 1.0,
                categoryPercentage: 1.0 }}]
        }},
        options: {{ responsive:true, maintainAspectRatio:false,
            plugins:{{ legend:{{display:false}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ x:{{grid:{{display:false}}}}, y:{{grid:{{color: GRID_COLOR}}}} }}
        }}
    }});"""

    # ── 瀑布图（Chart.js 浮动柱） ─────────────────────────────────────────────
    elif c_type == "waterfall":
        vals_raw = chart.get('values', [])
        pos_c = colors[1] if len(colors) > 1 else colors[0]
        neg_c = colors[3] if len(colors) > 3 else colors[-1]
        neutral_c = colors[0]
        total_rows = len(vals_raw)
        bases, bars, bar_colors = [], [], []
        running = 0
        for idx, v in enumerate(vals_raw):
            is_anchor = (idx == 0 or idx == total_rows - 1)
            if is_anchor:
                bases.append(0)
                bars.append(abs(v))
                bar_colors.append(neutral_c)
            else:
                bases.append(min(running, running + v))
                bars.append(abs(v))
                bar_colors.append(pos_c if v >= 0 else neg_c)
            running += v
        datasets_str = (
            f'[{{label:"基础",data:{json.dumps(bases)},backgroundColor:"rgba(0,0,0,0)",'
            f'borderWidth:0,borderSkipped:false}},'
            f'{{label:"变化",data:{json.dumps(bars)},backgroundColor:{json.dumps(bar_colors)},'
            f'borderRadius:4,borderSkipped:false}}]'
        )
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bar',
        data: {{ labels: {labels_json}, datasets: {datasets_str} }},
        options: {{ responsive:true, maintainAspectRatio:false,
            plugins:{{ legend:{{display:false}},
                tooltip:{{...TOOLTIP_STYLE, callbacks:{{
                    label: function(ctx) {{
                        if(ctx.datasetIndex===0) return null;
                        return ' ' + {values_json}[ctx.dataIndex];
                    }}
                }}}}
            }},
            scales:{{ x:{{stacked:true,grid:{{display:false}}}}, y:{{stacked:true,grid:{{color:GRID_COLOR}}}} }}
        }}
    }});"""

    # ── 蝴蝶图（两组数据对称，左侧取负） ────────────────────────────────────
    elif c_type == "butterfly":
        multi = chart.get('multi_datasets')
        if multi and len(multi) >= 2:
            lvals = [-(v if v is not None else 0) for v in multi[0]['values']]
            rvals = [v if v is not None else 0 for v in multi[1]['values']]
            lh = multi[0]['label']
            rh = multi[1]['label']
        else:
            lvals = [-(v if v is not None else 0) for v in chart.get('values', [])]
            rvals = chart.get('values2', lvals)
            lh, rh = y_label, y_label
        c0, c1 = colors[0], colors[1] if len(colors) > 1 else colors[0]
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bar',
        data: {{ labels: {labels_json}, datasets: [
            {{label:{json.dumps(lh)},data:{json.dumps(lvals)},backgroundColor:"{c0}",borderRadius:4,borderSkipped:false}},
            {{label:{json.dumps(rh)},data:{json.dumps(rvals)},backgroundColor:"{c1}",borderRadius:4,borderSkipped:false}}
        ]}},
        options: {{ responsive:true, maintainAspectRatio:false, indexAxis:'y',
            plugins:{{ legend:{{display:true}},
                tooltip:{{...TOOLTIP_STYLE, callbacks:{{
                    label: ctx => ' ' + ctx.dataset.label + ': ' + Math.abs(ctx.parsed.x)
                }}}}
            }},
            scales:{{
                x:{{stacked:true, grid:{{color:GRID_COLOR}}, ticks:{{callback: v => Math.abs(v)}}}},
                y:{{stacked:true, grid:{{display:false}}}}
            }}
        }}
    }});"""

    # ── 漏斗图（SVG 梯形，返回 HTML 字符串） ─────────────────────────────────
    elif c_type == "funnel":
        vals = chart.get('values', [])
        labels_list = chart.get('labels', [])
        mx = max(vals) if vals else 1
        n_seg = len(vals)
        seg_h, gap = 52, 3
        svg_h = n_seg * seg_h + (n_seg - 1) * gap + 4
        vb_w, cx = 600, 300
        widths = [v / mx * vb_w * 0.92 for v in vals]
        polys, label_tags = [], []
        for i in range(n_seg):
            top_w = widths[i]
            bot_w = widths[i + 1] if i + 1 < n_seg else widths[i] * 0.88
            y_top = i * (seg_h + gap)
            y_bot = y_top + seg_h
            c = colors[i % len(colors)]
            pts = (f'{cx - top_w/2:.1f},{y_top} {cx + top_w/2:.1f},{y_top} '
                   f'{cx + bot_w/2:.1f},{y_bot} {cx - bot_w/2:.1f},{y_bot}')
            polys.append(f'<polygon points="{pts}" fill="{c}" opacity="0.92"/>')
            rate = f'{vals[i]/vals[0]*100:.1f}%' if i > 0 and vals[0] else ''
            lbl = labels_list[i] if i < len(labels_list) else ''
            raw_v = int(vals[i]) if vals[i] == int(vals[i]) else vals[i]
            mid_y = y_top + seg_h * 0.58
            label_tags.append(
                f'<text x="{cx}" y="{mid_y:.1f}" text-anchor="middle" '
                f'font-size="13" font-weight="600" fill="#fff" font-family="sans-serif">'
                f'{lbl}: {raw_v}{"  (" + rate + ")" if rate else ""}</text>'
            )
        svg = (f'<svg viewBox="0 0 {vb_w} {svg_h}" width="100%" '
               f'style="display:block;margin:0.5rem auto;max-height:320px">'
               f'{"".join(polys)}{"".join(label_tags)}</svg>')
        # 返回特殊标记：以 __SVG__ 开头，让 generate_html 知道这是 SVG 而非 JS
        # 返回字典而非字符串，避免 title 含 "|" 时解析错误
        return {'__type__': 'svg', 'chart_id': chart_id,
                'title': chart.get('title', ''), 'html': svg}

    # ── 差值/发散柱状图（正绿负红，水平方向） ────────────────────────────────
    elif c_type in ("bar-diff", "diverging"):
        vals_raw = chart.get('values', [])
        pos_c = colors[1] if len(colors) > 1 else colors[0]
        neg_c = colors[3] if len(colors) > 3 else colors[-1]
        bar_colors = [pos_c if v >= 0 else neg_c for v in vals_raw]
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bar',
        data: {{ labels: {labels_json}, datasets: [{{
            label: {json.dumps(y_label)},
            data: {values_json},
            backgroundColor: {json.dumps(bar_colors)},
            borderRadius: 3, borderSkipped: false
        }}]}},
        options: {{ responsive:true, maintainAspectRatio:false, indexAxis:'y',
            plugins:{{ legend:{{display:false}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ x:{{grid:{{color:GRID_COLOR}}}}, y:{{grid:{{display:false}}}} }}
        }}
    }});"""

    # ── 环形图 / 饼图 ─────────────────────────────────────────────────────────
    elif c_type in ("doughnut", "pie"):
        cjs_type = c_type
        cutout = "'55%'" if c_type == "doughnut" else "0"
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: '{cjs_type}',
        data: {{
            labels: {labels_json},
            datasets: [{{ data: {values_json},
                backgroundColor: {bg_colors},
                borderWidth: 2, borderColor: 'transparent',
                hoverOffset: 8 }}]
        }},
        options: {{ responsive:true, maintainAspectRatio:false,
            cutout: {cutout},
            plugins:{{
                legend:{{ display:true, position:'right',
                    labels:{{ boxWidth:12, font:{{size:11}} }} }},
                tooltip: TOOLTIP_STYLE
            }}
        }}
    }});"""

    # ── 水平柱状图 ────────────────────────────────────────────────────────────
    elif c_type in ("horizontalBar", "bar-h"):
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bar',
        data: {{
            labels: {labels_json},
            datasets: [{{ label: '{y_label}',
                data: {values_json},
                backgroundColor: {bg_colors},
                borderRadius: 4, borderSkipped: false }}]
        }},
        options: {{ responsive:true, maintainAspectRatio:false, indexAxis: 'y',
            plugins:{{ legend:{{display:false}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ x:{{grid:{{color: GRID_COLOR}}}}, y:{{grid:{{display:false}}}} }}
        }}
    }});"""

    # ── 堆叠柱状图 ────────────────────────────────────────────────────────────
    elif c_type in ("stackedBar", "bar-stacked"):
        multi = chart.get('multi_datasets')
        if multi:
            ds_parts = []
            total_ds = len(multi)
            for di, ds in enumerate(multi):
                c = colors[di % len(colors)]
                r = 4
                if total_ds == 1:
                    br = f'{{topLeft:{r},topRight:{r},bottomLeft:{r},bottomRight:{r}}}'
                elif di == 0:
                    br = f'{{topLeft:0,topRight:0,bottomLeft:{r},bottomRight:{r}}}'
                elif di == total_ds - 1:
                    br = f'{{topLeft:{r},topRight:{r},bottomLeft:0,bottomRight:0}}'
                else:
                    br = '0'
                ds_parts.append(
                    f'{{label:{json.dumps(ds["label"])},data:{json.dumps(ds["values"])},'
                    f'backgroundColor:"{c}",borderRadius:{br},borderSkipped:false}}'
                )
            datasets_str = ','.join(ds_parts)
        else:
            datasets_str = (f'{{label:{json.dumps(y_label)},data:{values_json},'
                            f'backgroundColor:"{c_color}cc",borderRadius:4,borderSkipped:false}}')
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bar',
        data: {{ labels: {labels_json}, datasets: [{datasets_str}] }},
        options: {{ responsive:true, maintainAspectRatio:false,
            plugins:{{ legend:{{display:true}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ x:{{stacked:true,grid:{{display:false}}}}, y:{{stacked:true,grid:{{color:GRID_COLOR}}}} }}
        }}
    }});"""

    # ── 散点图 ────────────────────────────────────────────────────────────────
    elif c_type == "scatter":
        vals = chart.get('values', [])
        lbls = chart.get('labels', [])
        scatter_data = json.dumps([{"x": lbls[i], "y": vals[i]} for i in range(min(len(lbls), len(vals)))])
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'scatter',
        data: {{
            datasets: [{{ label: '{y_label}',
                data: {scatter_data},
                backgroundColor: '{c_color}99',
                pointRadius: 5, pointHoverRadius: 8 }}]
        }},
        options: {{ responsive:true, maintainAspectRatio:false,
            plugins:{{ legend:{{display:false}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ x:{{grid:{{color: GRID_COLOR}}}}, y:{{grid:{{color: GRID_COLOR}}}} }}
        }}
    }});"""

    # ── 气泡图 ────────────────────────────────────────────────────────────────
    elif c_type == "bubble":
        vals = chart.get('values', [])
        lbls = chart.get('labels', [])
        vals2 = chart.get('values2') or vals
        r_max = max(abs(v) for v in vals2) if vals2 else 1
        bubble_data = json.dumps([
            {"x": lbls[i], "y": vals[i],
             "r": max(4, min(30, abs(vals2[i]) / (r_max or 1) * 20))}
            for i in range(min(len(lbls), len(vals)))
        ])
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bubble',
        data: {{
            datasets: [{{ label: '{y_label}',
                data: {bubble_data},
                backgroundColor: '{c_color}88',
                borderColor: '{c_color}' }}]
        }},
        options: {{ responsive:true, maintainAspectRatio:false,
            plugins:{{ legend:{{display:false}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ x:{{grid:{{color: GRID_COLOR}}}}, y:{{grid:{{color: GRID_COLOR}}}} }}
        }}
    }});"""

    # ── 默认：柱状图（ECharts 专属类型暂时降级） ─────────────────────────────
    else:
        # treemap / sunburst / sankey / gauge / polar / heatmap / boxplot /
        # wordcloud / gantt / violin → 批次B，当前降级为 bar
        n_labels = len(chart['labels'])
        index_axis = 'y' if n_labels > 8 else 'x'
        axis_key = 'false' if index_axis == 'x' else 'true'
        return f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bar',
        data: {{
            labels: {labels_json},
            datasets: [{{ label: '{y_label}',
                data: {values_json},
                backgroundColor: {bg_colors},
                borderRadius: 6, borderSkipped: false }}]
        }},
        options: {{ responsive:true, maintainAspectRatio:false, indexAxis: '{index_axis}',
            plugins:{{ legend:{{display:false}}, tooltip: TOOLTIP_STYLE }},
            scales:{{ x:{{grid:{{display: {axis_key}, color: GRID_COLOR}}}}, y:{{grid:{{color: GRID_COLOR}}}} }}
        }}
    }});"""


def generate_html(analysis, theme_name, title, source_file, docs_url=None):
    theme = THEMES.get(theme_name, THEMES["electric-studio"])
    is_light = theme.get("light", False)
    colors = theme["chart_colors"]

    # 图表 JS + HTML
    charts_js = ""
    charts_html = ""
    for i, chart in enumerate(analysis["charts"][:4]):
        chart_id = f"chart_{i}"
        c_colors = [colors[j % len(colors)] for j in range(12)]

        render_result = _render_chart_js(chart_id, chart, c_colors)

        if isinstance(render_result, dict) and render_result.get('__type__') == 'svg':
            # SVG 自绘图表（漏斗图等）：直接插入 HTML，不需要 canvas
            svg_title = render_result['title'] or chart['title']
            svg_body  = render_result['html']
            charts_html += f"""
        <div class="chart-card">
            <div class="chart-title">{svg_title}</div>
            <div class="chart-wrap" style="height:auto;padding:0.5rem 0">{svg_body}</div>
        </div>"""
        else:
            charts_html += f"""
        <div class="chart-card">
            <div class="chart-title">{chart['title']}</div>
            <div class="chart-wrap"><canvas id="{chart_id}"></canvas></div>
        </div>"""
            charts_js += render_result

    # KPI 卡片 HTML
    kpi_html = ""
    for kpi in analysis["kpis"][:6]:
        if kpi["is_percent"]:
            fmt_val = f"{kpi['value']:.1f}%"
            data_target = ""
        elif kpi["value"] >= 1000:
            fmt_val = f"{kpi['value']:,.0f}"
            data_target = f'data-target="{int(kpi["value"])}"'
        else:
            fmt_val = f"{kpi['value']:.2f}"
            data_target = ""

        kpi_html += f"""
        <div class="kpi-card">
            <div class="kpi-label">{kpi['label']}</div>
            <div class="kpi-value" {data_target}>{fmt_val}</div>
            <div class="kpi-sub">{kpi['subtitle']}</div>
        </div>"""

    # 数据表格 HTML
    table_html = ""
    if analysis["table_data"]:
        td = analysis["table_data"]
        thead = "".join(f"<th>{h}</th>" for h in td["headers"])
        tbody = ""
        for row in td["rows"]:
            cells = "".join(f"<td>{v}</td>" for v in row)
            tbody += f"<tr>{cells}</tr>"
        note = f" <span class='table-note'>（显示前 20 行，共 {td['total_rows']} 行）</span>" if td["total_rows"] > 20 else ""
        table_html = f"""
    <section class="table-section">
        <div class="section-header">
            <h3 class="section-title">数据预览{note}</h3>
            <button class="export-btn" onclick="exportToExcel()" title="导出为 Excel">
                <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                    <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                    <polyline points="7 10 12 15 17 10"/>
                    <line x1="12" y1="15" x2="12" y2="3"/>
                </svg>
                导出 Excel
            </button>
        </div>
        <div class="table-wrap">
            <table class="data-table" id="exportTable">
                <thead><tr>{thead}</tr></thead>
                <tbody>{tbody}</tbody>
            </table>
        </div>
    </section>"""

    # Docs 链接横幅
    docs_banner = ""
    if docs_url:
        docs_banner = f"""
    <div class="docs-banner">
        <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" style="flex-shrink:0">
            <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
            <polyline points="14 2 14 8 20 8"/>
            <line x1="16" y1="13" x2="8" y2="13"/>
            <line x1="16" y1="17" x2="8" y2="17"/>
            <polyline points="10 9 9 9 8 9"/>
        </svg>
        <span>数据已同步上传至 Docs 文档：</span>
        <a href="{docs_url}" target="_blank" rel="noopener">{docs_url}</a>
    </div>"""

    font_link = f'<link href="{theme["font_url"]}" rel="stylesheet">' if theme.get("font_url") else ""
    font_extra = theme.get("font_extra", "")
    text_color_for_light = "color: var(--text);" if is_light else ""
    now_str = datetime.now().strftime("%Y年%m月%d日 %H:%M")

    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{title}</title>
{font_link}
{font_extra}
<!-- Chart.js：唯一允许的外部依赖 -->
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<!-- SheetJS：浏览器端导出 Excel，无需服务器 -->
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>
/* === 基础重置 (来自 frontend-slides viewport-base.css) === */
*, *::before, *::after {{ box-sizing: border-box; margin: 0; padding: 0; }}
html {{ font-size: clamp(13px, 1.4vw, 17px); }}
@media (prefers-reduced-motion: reduce) {{
    *, *::before, *::after {{ animation-duration: 0.01ms !important; transition-duration: 0.01ms !important; }}
}}

/* === 主题变量 ({theme_name}) === */
:root {{
    {theme['vars']}
}}

/* === 布局 === */
body {{ font-family: var(--font); {theme['bg_effect']} color: var(--text); min-height: 100vh; {text_color_for_light} }}
.dashboard {{ max-width: 1400px; margin: 0 auto; padding: clamp(1rem, 3vw, 2.5rem); }}

/* === 顶部横幅（Docs 链接） === */
.docs-banner {{
    display: flex; align-items: center; gap: 0.6rem; flex-wrap: wrap;
    background: rgba(67,97,238,0.12); border: 1px solid rgba(67,97,238,0.3);
    border-radius: 10px; padding: 0.7rem 1.1rem;
    margin-bottom: clamp(1rem, 2.5vw, 1.5rem);
    font-size: clamp(0.72rem, 1vw, 0.85rem); color: var(--text);
}}
.docs-banner a {{ color: var(--accent); text-decoration: none; font-weight: 600; }}
.docs-banner a:hover {{ text-decoration: underline; }}

/* === 头部 === */
.header {{ margin-bottom: clamp(1.5rem, 4vw, 3rem); }}
.header-top {{ display: flex; align-items: flex-start; justify-content: space-between; flex-wrap: wrap; gap: 1rem; }}
.header-eyebrow {{
    font-size: clamp(0.62rem, 0.9vw, 0.78rem);
    letter-spacing: 0.1em; color: var(--text-dim); margin-bottom: 0.5rem;
}}
.header h1 {{
    font-size: clamp(1.8rem, 4vw, 3.2rem); font-weight: 800; line-height: 1.1;
    font-family: var(--font);
}}
.header-sub {{ color: var(--text-dim); margin-top: 0.4rem; font-size: clamp(0.8rem, 1.2vw, 1rem); }}

/* === 导出按钮 === */
.export-btn {{
    display: inline-flex; align-items: center; gap: 0.4rem;
    background: rgba(67,97,238,0.15); border: 1px solid rgba(67,97,238,0.4);
    color: var(--text); border-radius: 8px; padding: 0.45rem 0.9rem;
    font-size: clamp(0.68rem, 0.9vw, 0.8rem); font-family: var(--font);
    cursor: pointer; transition: all 0.2s ease; white-space: nowrap;
}}
.export-btn:hover {{
    background: rgba(67,97,238,0.3); border-color: rgba(67,97,238,0.7);
    transform: translateY(-1px);
}}

/* === KPI 网格 === */
.kpi-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
    gap: clamp(0.75rem, 2vw, 1.25rem);
    margin-bottom: clamp(1.5rem, 4vw, 2.5rem);
}}
.kpi-card {{
    background: var(--kpi-bg); border: 1px solid var(--kpi-border);
    border-radius: 12px; padding: clamp(1rem, 2.5vw, 1.5rem);
    position: relative; overflow: hidden;
    transition: transform 0.2s ease, box-shadow 0.2s ease;
}}
.kpi-card:hover {{ transform: translateY(-2px); box-shadow: 0 8px 24px rgba(0,0,0,0.15); }}
.kpi-card::before {{
    content: ''; position: absolute; top: 0; left: 0;
    width: 3px; height: 100%; background: var(--accent);
}}
.kpi-label {{
    font-size: clamp(0.62rem, 0.9vw, 0.78rem);
    letter-spacing: 0.07em; color: var(--text-dim); margin-bottom: 0.4rem;
}}
.kpi-value {{
    font-size: clamp(1.5rem, 3vw, 2.4rem); font-weight: 800; line-height: 1;
    font-family: var(--font);
}}
.kpi-sub {{ font-size: clamp(0.62rem, 0.85vw, 0.75rem); color: var(--text-dim); margin-top: 0.3rem; }}

/* === 图表网格 === */
.chart-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(380px, 1fr));
    gap: clamp(1rem, 2.5vw, 1.75rem);
    margin-bottom: clamp(1.5rem, 4vw, 2.5rem);
}}
.chart-card {{
    background: var(--surface); border: 1px solid var(--border);
    border-radius: 14px; padding: clamp(1rem, 2.5vw, 1.75rem);
}}
.chart-title {{
    font-size: clamp(0.82rem, 1.2vw, 1rem); font-weight: 700;
    margin-bottom: 1.25rem; color: var(--text);
}}
.chart-wrap {{ position: relative; height: clamp(180px, 22vh, 300px); }}

/* === 数据表格 === */
.table-section {{ margin-bottom: 2rem; }}
.section-header {{ display: flex; align-items: center; justify-content: space-between; margin-bottom: 1rem; flex-wrap: wrap; gap: 0.5rem; }}
.section-title {{
    font-size: clamp(1rem, 1.6vw, 1.25rem); font-weight: 700; color: var(--text);
}}
.table-note {{ font-size: 0.75em; opacity: 0.6; font-weight: 400; }}
.table-wrap {{ overflow-x: auto; border-radius: 10px; border: 1px solid var(--border); }}
.data-table {{ width: 100%; border-collapse: collapse; font-size: clamp(0.72rem, 1vw, 0.85rem); }}
.data-table th {{
    background: var(--accent); color: white;
    padding: 0.65rem 0.9rem; text-align: left; font-weight: 700;
    font-size: clamp(0.62rem, 0.85vw, 0.75rem); white-space: nowrap;
}}
.data-table td {{
    padding: 0.5rem 0.9rem; border-bottom: 1px solid var(--border);
    color: var(--text); white-space: nowrap;
}}
.data-table tr:last-child td {{ border-bottom: none; }}
.data-table tr:hover td {{ background: rgba(128,128,128,0.07); transition: background 0.15s; }}

/* === 底部 === */
.footer {{
    margin-top: 2rem; padding-top: 1rem; border-top: 1px solid var(--border);
    font-size: clamp(0.65rem, 0.9vw, 0.78rem); color: var(--text-dim);
    display: flex; justify-content: space-between; flex-wrap: wrap; gap: 0.5rem;
}}

/* === 响应式 === */
@media (max-width: 768px) {{
    .chart-grid {{ grid-template-columns: 1fr; }}
    .kpi-grid {{ grid-template-columns: repeat(2, 1fr); }}
}}
@media (max-width: 480px) {{
    .kpi-grid {{ grid-template-columns: 1fr; }}
}}
</style>
</head>
<body>
<div class="dashboard">

    {docs_banner}

    <!-- 头部 -->
    <header class="header">
        <div class="header-top">
            <div>
                <p class="header-eyebrow">数据看板 · {source_file}</p>
                <h1>{title}</h1>
                <p class="header-sub">共 {analysis['shape'][0]:,} 行 × {analysis['shape'][1]} 列 · 主题：{theme_name} · 生成于 {now_str}</p>
            </div>
            <button class="export-btn" onclick="exportToExcel()" title="将当前数据导出为 Excel 文件">
                <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                    <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                    <polyline points="7 10 12 15 17 10"/>
                    <line x1="12" y1="15" x2="12" y2="3"/>
                </svg>
                导出 Excel
            </button>
        </div>
    </header>

    <!-- KPI 卡片 -->
    <div class="kpi-grid">{kpi_html}
    </div>

    <!-- 图表 -->
    <div class="chart-grid">{charts_html}
    </div>

    <!-- 数据表格 -->
    {table_html}

    <!-- 底部 -->
    <footer class="footer">
        <span>由 data-analysis-suite skill 生成</span>
        <span>样式：{theme_name}（frontend-slides，MIT 协议）</span>
    </footer>

</div>

<script>
/* ── Chart.js 主题设置 ── */
const IS_LIGHT = {str(is_light).lower()};
const GRID_COLOR = IS_LIGHT ? 'rgba(0,0,0,0.06)' : 'rgba(255,255,255,0.06)';
const TEXT_COLOR = IS_LIGHT ? 'rgba(0,0,0,0.75)' : 'rgba(255,255,255,0.75)';

Chart.defaults.color = TEXT_COLOR;
Chart.defaults.borderColor = GRID_COLOR;
Chart.defaults.font.family = getComputedStyle(document.documentElement)
    .getPropertyValue('--font').trim() || 'sans-serif';

const TOOLTIP_STYLE = {{
    backgroundColor: IS_LIGHT ? '#ffffff' : '#1a1a2e',
    titleColor: IS_LIGHT ? '#1a1a1a' : '#ffffff',
    bodyColor: IS_LIGHT ? 'rgba(0,0,0,0.75)' : 'rgba(255,255,255,0.8)',
    borderColor: getComputedStyle(document.documentElement).getPropertyValue('--accent').trim(),
    borderWidth: 1, cornerRadius: 8, padding: 12,
}};

/* ── 生成所有图表 ── */
{charts_js}

/* ── KPI 数字动画（滚动触发） ── */
const fmt = new Intl.NumberFormat('zh-CN');
document.querySelectorAll('[data-target]').forEach(el => {{
    const target = parseInt(el.dataset.target);
    const observer = new IntersectionObserver(([entry]) => {{
        if (!entry.isIntersecting) return;
        observer.disconnect();
        let start = null;
        const animate = (ts) => {{
            if (!start) start = ts;
            const p = Math.min((ts - start) / 1200, 1);
            const e = 1 - Math.pow(1 - p, 3);
            el.textContent = fmt.format(Math.round(target * e));
            if (p < 1) requestAnimationFrame(animate);
        }};
        requestAnimationFrame(animate);
    }}, {{ threshold: 0.5 }});
    observer.observe(el);
}});

/* ── 导出 Excel（SheetJS 浏览器端，无需服务器） ── */
function exportToExcel() {{
    const table = document.getElementById('exportTable');
    if (!table) {{
        // 没有表格时，导出 KPI 数据
        const kpiData = [];
        document.querySelectorAll('.kpi-card').forEach(card => {{
            const label = card.querySelector('.kpi-label')?.textContent || '';
            const value = card.querySelector('.kpi-value')?.textContent || '';
            kpiData.push({{ '指标': label, '数值': value }});
        }});
        const ws = XLSX.utils.json_to_sheet(kpiData);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'KPI汇总');
        XLSX.writeFile(wb, '{title}_导出.xlsx');
        return;
    }}

    const wb = XLSX.utils.book_new();

    // 主数据表
    const ws = XLSX.utils.table_to_sheet(table);
    XLSX.utils.book_append_sheet(wb, ws, '数据');

    // KPI 汇总表
    const kpiRows = [['指标', '数值', '备注']];
    document.querySelectorAll('.kpi-card').forEach(card => {{
        const label = card.querySelector('.kpi-label')?.textContent || '';
        const value = card.querySelector('.kpi-value')?.textContent || '';
        const sub   = card.querySelector('.kpi-sub')?.textContent || '';
        kpiRows.push([label, value, sub]);
    }});
    const wsKpi = XLSX.utils.aoa_to_sheet(kpiRows);
    XLSX.utils.book_append_sheet(wb, wsKpi, 'KPI汇总');

    const fileName = '{title}_导出_' + new Date().toLocaleDateString('zh-CN').replace(/\//g,'-') + '.xlsx';
    XLSX.writeFile(wb, fileName);
}}
</script>
</body>
</html>"""

    return html


# ─── 上传至 Docs ──────────────────────────────────────────────────────────────

def upload_to_docs(excel_path: Path, title: str) -> str:
    """
    将 Excel 文件上传至快手内网 Docs（调用 docs-shuttle skill）
    返回 Docs 链接，失败返回空字符串
    """
    skill_dir = Path.home() / ".codeflicker" / "internal" / "skills" / "docs-shuttle" / "scripts"
    push_script = skill_dir / "push_excel.py"

    if not push_script.exists():
        # 备用：尝试通用上传脚本
        push_script = skill_dir / "upload.py"

    if not push_script.exists():
        print("⚠️  docs-shuttle 上传脚本未找到，跳过 Docs 上传。")
        print(f"   请手动运行 docs-shuttle skill 将 {excel_path} 上传至 Docs。")
        return ""

    try:
        result = subprocess.run(
            ["python3", str(push_script), str(excel_path), "--title", title, "--format", "excel"],
            capture_output=True, text=True, timeout=60
        )
        # 从输出中提取 Docs 链接
        for line in result.stdout.splitlines():
            if "https://docs" in line or "corp.kuaishou" in line:
                # 提取 URL
                import re
                urls = re.findall(r'https?://[^\s]+', line)
                if urls:
                    return urls[0]
        if result.returncode != 0:
            print(f"⚠️  Docs 上传失败: {result.stderr[:200]}")
    except Exception as e:
        print(f"⚠️  Docs 上传异常: {e}")

    return ""


# ─── 主程序 ───────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Excel/CSV → 精美交互式 HTML 数据看板（中文界面）",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
主题（15种）:
  浅色: enterprise-design（推荐）, light-business, notebook-tabs,
        pastel-geometry, swiss-modern, paper-ink, vintage-editorial, split-pastel
  深色: electric-studio, bold-signal, creative-voltage,
        dark-botanical, neon-cyber, terminal-green

示例:
  python3 excel_to_html.py data.xlsx report.html
  python3 excel_to_html.py data.xlsx report.html --theme enterprise-design --title "月度看板"
  python3 excel_to_html.py data.xlsx report.html --upload-docs --title "月度数据报告"
        """
    )
    parser.add_argument("input", help="输入文件（Excel .xlsx 或 CSV）")
    parser.add_argument("output", help="输出 HTML 文件")
    parser.add_argument("--theme", "-t", default="enterprise-design",
                        choices=list(THEMES.keys()), help="视觉主题（默认：enterprise-design）")
    parser.add_argument("--title", help="看板标题（默认使用文件名）")
    parser.add_argument("--sheet", help="工作表名称（仅 Excel，默认第一个工作表）")
    parser.add_argument("--upload-docs", action="store_true",
                        help="同时上传至快手内网 Docs 并在 HTML 中显示链接")
    args = parser.parse_args()

    # 读取数据
    input_path = Path(args.input)
    if not input_path.exists():
        print(f"错误：文件不存在：{args.input}")
        sys.exit(1)

    print(f"📊 正在读取 {args.input}...")
    if input_path.suffix.lower() in ['.xlsx', '.xls', '.xlsm']:
        df = pd.read_excel(args.input, sheet_name=args.sheet or 0)
    else:
        df = pd.read_csv(args.input)

    print(f"   数据规模：{df.shape[0]:,} 行 × {df.shape[1]} 列")

    # 分析数据
    print("🔍 正在分析数据...")
    analysis = analyze_dataframe(df)
    print(f"   发现 KPI 指标：{len(analysis['kpis'])} 个")
    print(f"   生成图表数量：{len(analysis['charts'])} 个")

    title = args.title or input_path.stem.replace('_', ' ').replace('-', ' ')

    # 上传 Docs（可选）
    docs_url = ""
    if args.upload_docs:
        print("📤 正在上传至 Docs...")
        docs_url = upload_to_docs(input_path, title)
        if docs_url:
            print(f"   ✅ Docs 链接：{docs_url}")
        else:
            print("   ⚠️  Docs 上传未成功，HTML 中将不显示链接")

    # 生成 HTML
    print(f"🎨 正在生成 HTML（主题：{args.theme}）...")
    html = generate_html(analysis, args.theme, title, input_path.name, docs_url=docs_url)

    # 保存
    output_path = Path(args.output)
    output_path.write_text(html, encoding='utf-8')
    size_kb = output_path.stat().st_size / 1024
    print(f"✅ 已保存：{args.output}（{size_kb:.0f} KB）")
    print(f"   打开命令：open {args.output}")

    if docs_url:
        print(f"   Docs 文档：{docs_url}")


if __name__ == "__main__":
    main()
