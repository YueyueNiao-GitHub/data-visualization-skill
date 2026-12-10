#!/usr/bin/env python3
"""
Docs/Markdown → 精美交互式 HTML 报告 + 自动导出 Excel（中文界面）

基于 data-analysis-suite skill + frontend-slides 美学
(zarazhangrui/frontend-slides, MIT License)

用法：
    python3 docs_to_html.py input.md output.html
    python3 docs_to_html.py input.md output.html --theme notebook-tabs
    python3 docs_to_html.py input.md output.html --theme electric-studio --title "我的报告"
    python3 docs_to_html.py input.docx output.html --theme paper-ink
    # 同时生成 Excel：
    python3 docs_to_html.py input.md output.html --export-excel

主题: notebook-tabs（默认），electric-studio, bold-signal, creative-voltage,
      dark-botanical, pastel-geometry, neon-cyber, terminal-green,
      swiss-modern, paper-ink, vintage-editorial, split-pastel

依赖：
    pip install markdown2 beautifulsoup4 pandas openpyxl
    pip install python-docx  # 处理 .docx 输入（可选）
"""

import argparse
import json
import re
import sys
from pathlib import Path
from datetime import datetime

try:
    import markdown2
except ImportError:
    print("Warning: markdown2 not installed. Run: pip install markdown2")
    markdown2 = None

try:
    from bs4 import BeautifulSoup
except ImportError:
    print("Warning: beautifulsoup4 not installed. Run: pip install beautifulsoup4")
    BeautifulSoup = None


# ─── Theme Definitions ────────────────────────────────────────────────────────

THEMES = {
    "notebook-tabs": {
        "type": "light",
        "font_url": "https://fonts.googleapis.com/css2?family=Bodoni+Moda:wght@400;700&family=DM+Sans:wght@400;500&display=swap",
        "vars": """
            --bg-outer: #2d2d2d;
            --bg-page: #f8f6f1;
            --text-primary: #1a1a1a;
            --text-secondary: #666;
            --font-display: 'Bodoni Moda', serif;
            --font-body: 'DM Sans', sans-serif;
            --tab-1: #98d4bb;
            --tab-2: #c7b8ea;
            --tab-3: #f4b8c5;
            --tab-4: #a8d8ea;
            --tab-5: #ffe6a7;
            --accent: #5a7c6a;
            --accent-light: rgba(98,212,187,0.15);
            --border: rgba(26,26,26,0.12);
            --chart-colors: #98d4bb,#c7b8ea,#f4b8c5,#a8d8ea,#ffe6a7;
        """,
        "chart_colors": ["#98d4bb", "#c7b8ea", "#f4b8c5", "#a8d8ea", "#ffe6a7", "#ff9f9f"],
        "body_bg": "#2d2d2d",
        "has_tabs": True,
    },
    "electric-studio": {
        "type": "dark",
        "font_url": "https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;800&display=swap",
        "vars": """
            --bg-outer: #0a0a0a;
            --bg-page: #111827;
            --text-primary: #ffffff;
            --text-secondary: rgba(255,255,255,0.65);
            --font-display: 'Manrope', sans-serif;
            --font-body: 'Manrope', sans-serif;
            --accent: #4361ee;
            --accent-light: rgba(67,97,238,0.12);
            --border: rgba(255,255,255,0.08);
            --chart-colors: #4361ee,#70AD47,#ED7D31,#FF5722,#00B4D8,#c77dff;
        """,
        "chart_colors": ["#4361ee", "#70AD47", "#ED7D31", "#FF5722", "#00B4D8", "#c77dff"],
        "body_bg": "#0a0a0a",
        "has_tabs": False,
    },
    "bold-signal": {
        "type": "dark",
        "font_url": "https://fonts.googleapis.com/css2?family=Archivo+Black&family=Space+Grotesk:wght@400;500&display=swap",
        "vars": """
            --bg-outer: #1a1a1a;
            --bg-page: #1a1a1a;
            --text-primary: #ffffff;
            --text-secondary: rgba(255,255,255,0.6);
            --font-display: 'Archivo Black', sans-serif;
            --font-body: 'Space Grotesk', sans-serif;
            --accent: #FF5722;
            --accent-light: rgba(255,87,34,0.12);
            --border: rgba(255,255,255,0.08);
            --chart-colors: #FF5722,#FFC107,#ffffff,#F44336,#FF9800,#FFEB3B;
        """,
        "chart_colors": ["#FF5722", "#FFC107", "#ffffff", "#F44336", "#FF9800", "#FFEB3B"],
        "body_bg": "#1a1a1a",
        "has_tabs": False,
    },
    "dark-botanical": {
        "type": "dark",
        "font_url": "https://fonts.googleapis.com/css2?family=Cormorant:ital,wght@0,400;0,600;1,400&family=IBM+Plex+Sans:wght@300;400&display=swap",
        "vars": """
            --bg-outer: #0f0f0f;
            --bg-page: #0f0f0f;
            --text-primary: #e8e4df;
            --text-secondary: #9a9590;
            --font-display: 'Cormorant', serif;
            --font-body: 'IBM Plex Sans', sans-serif;
            --accent: #d4a574;
            --accent-light: rgba(212,165,116,0.1);
            --border: rgba(232,228,223,0.1);
            --chart-colors: #d4a574,#e8b4b8,#c9b896,#9a9590,#7c6b5a,#b5c4a0;
        """,
        "chart_colors": ["#d4a574", "#e8b4b8", "#c9b896", "#9a9590", "#7c6b5a", "#b5c4a0"],
        "body_bg": "#0f0f0f",
        "has_tabs": False,
    },
    "creative-voltage": {
        "type": "dark",
        "font_url": "https://fonts.googleapis.com/css2?family=Syne:wght@700;800&family=Space+Mono:wght@400;700&display=swap",
        "vars": """
            --bg-outer: #0a0f1c;
            --bg-page: #0d1b4b;
            --text-primary: #ffffff;
            --text-secondary: rgba(255,255,255,0.7);
            --font-display: 'Syne', sans-serif;
            --font-body: 'Space Mono', monospace;
            --accent: #d4ff00;
            --accent-light: rgba(212,255,0,0.1);
            --border: rgba(212,255,0,0.15);
            --chart-colors: #d4ff00,#0066ff,#ff6b35,#00ffcc,#ff00aa,#ffffff;
        """,
        "chart_colors": ["#d4ff00", "#0066ff", "#ff6b35", "#00ffcc", "#ff00aa", "#ffffff"],
        "body_bg": "#0a0f1c",
        "has_tabs": False,
    },
    "paper-ink": {
        "type": "light",
        "font_url": "https://fonts.googleapis.com/css2?family=Cormorant+Garamond:ital,wght@0,400;0,600;1,400&family=Source+Serif+4:wght@300;400&display=swap",
        "vars": """
            --bg-outer: #e8e5df;
            --bg-page: #faf9f7;
            --text-primary: #1a1a1a;
            --text-secondary: #555;
            --font-display: 'Cormorant Garamond', serif;
            --font-body: 'Source Serif 4', serif;
            --accent: #c41e3a;
            --accent-light: rgba(196,30,58,0.08);
            --border: rgba(26,26,26,0.12);
            --chart-colors: #c41e3a,#1a1a1a,#555,#8b7355,#a4634a,#6b4226;
        """,
        "chart_colors": ["#c41e3a", "#1a1a1a", "#555", "#8b7355", "#a4634a", "#6b4226"],
        "body_bg": "#e8e5df",
        "has_tabs": False,
    },
    "vintage-editorial": {
        "type": "light",
        "font_url": "https://fonts.googleapis.com/css2?family=Fraunces:wght@700;900&family=Work+Sans:wght@400;500&display=swap",
        "vars": """
            --bg-outer: #ede9e2;
            --bg-page: #f5f3ee;
            --text-primary: #1a1a1a;
            --text-secondary: #555;
            --font-display: 'Fraunces', serif;
            --font-body: 'Work Sans', sans-serif;
            --accent: #b5451b;
            --accent-light: rgba(181,69,27,0.08);
            --border: rgba(26,26,26,0.12);
            --chart-colors: #b5451b,#1a1a1a,#888,#c4a882,#7a5c38,#d4b896;
        """,
        "chart_colors": ["#b5451b", "#1a1a1a", "#888", "#c4a882", "#7a5c38", "#d4b896"],
        "body_bg": "#ede9e2",
        "has_tabs": False,
    },
    "terminal-green": {
        "type": "dark",
        "font_url": "https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;700&display=swap",
        "vars": """
            --bg-outer: #0d1117;
            --bg-page: #0d1117;
            --text-primary: #c9d1d9;
            --text-secondary: #6e7681;
            --font-display: 'JetBrains Mono', monospace;
            --font-body: 'JetBrains Mono', monospace;
            --accent: #39d353;
            --accent-light: rgba(57,211,83,0.08);
            --border: rgba(57,211,83,0.15);
            --chart-colors: #39d353,#00ff88,#64b5f6,#ff7043,#ffd54f,#ab47bc;
        """,
        "chart_colors": ["#39d353", "#00ff88", "#64b5f6", "#ff7043", "#ffd54f", "#ab47bc"],
        "body_bg": "#0d1117",
        "has_tabs": False,
    },
    "swiss-modern": {
        "type": "light",
        "font_url": "https://fonts.googleapis.com/css2?family=Archivo:wght@400;800&family=Nunito:wght@400;600&display=swap",
        "vars": """
            --bg-outer: #f0f0f0;
            --bg-page: #ffffff;
            --text-primary: #000000;
            --text-secondary: #444;
            --font-display: 'Archivo', sans-serif;
            --font-body: 'Nunito', sans-serif;
            --accent: #ff3300;
            --accent-light: rgba(255,51,0,0.06);
            --border: #000000;
            --chart-colors: #ff3300,#000000,#444,#888,#aaa,#ddd;
        """,
        "chart_colors": ["#ff3300", "#000000", "#444", "#888", "#aaa", "#ddd"],
        "body_bg": "#f0f0f0",
        "has_tabs": False,
    },
    "neon-cyber": {
        "type": "dark",
        "font_url": "",
        "font_extra": '<link href="https://api.fontshare.com/v2/css?f[]=clash-display@700,800&display=swap" rel="stylesheet">',
        "vars": """
            --bg-outer: #0a0f1c;
            --bg-page: #080d18;
            --text-primary: #e0f7ff;
            --text-secondary: rgba(224,247,255,0.6);
            --font-display: 'Clash Display', 'Syne', sans-serif;
            --font-body: 'Clash Display', 'Syne', sans-serif;
            --accent: #00ffcc;
            --accent-light: rgba(0,255,204,0.08);
            --border: rgba(0,255,204,0.2);
            --chart-colors: #00ffcc,#ff00aa,#4d7fff,#ffcc00,#ff6b35,#b380ff;
        """,
        "chart_colors": ["#00ffcc", "#ff00aa", "#4d7fff", "#ffcc00", "#ff6b35", "#b380ff"],
        "body_bg": "#0a0f1c",
        "has_tabs": False,
    },
    "pastel-geometry": {
        "type": "light",
        "font_url": "https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;700;800&display=swap",
        "vars": """
            --bg-outer: #b8cad8;
            --bg-page: #faf9f7;
            --text-primary: #1a1a1a;
            --text-secondary: #555;
            --font-display: 'Plus Jakarta Sans', sans-serif;
            --font-body: 'Plus Jakarta Sans', sans-serif;
            --accent: #9b8dc4;
            --accent-light: rgba(155,141,196,0.1);
            --border: rgba(0,0,0,0.08);
            --chart-colors: #f0b4d4,#a8d4c4,#9b8dc4,#7c6aad,#f0c4a4,#a4d4f0;
        """,
        "chart_colors": ["#f0b4d4", "#a8d4c4", "#9b8dc4", "#7c6aad", "#f0c4a4", "#a4d4f0"],
        "body_bg": "#b8cad8",
        "has_tabs": False,
    },
    "split-pastel": {
        "type": "light",
        "font_url": "https://fonts.googleapis.com/css2?family=Outfit:wght@400;500;700;800&display=swap",
        "vars": """
            --bg-outer: #f5e6dc;
            --bg-page: #f5f5f5;
            --text-primary: #1a1a1a;
            --text-secondary: #555;
            --font-display: 'Outfit', sans-serif;
            --font-body: 'Outfit', sans-serif;
            --accent: #9b8dc4;
            --accent-light: rgba(155,141,196,0.1);
            --border: rgba(0,0,0,0.08);
            --chart-colors: #9b8dc4,#f5a5c8,#7ec8a4,#f5c56a,#7ab4d8,#f57b5a;
        """,
        "chart_colors": ["#9b8dc4", "#f5a5c8", "#7ec8a4", "#f5c56a", "#7ab4d8", "#f57b5a"],
        "body_bg": "#f5e6dc",
        "has_tabs": False,
    },
    # ── 企业设计主题（EA 008 设计系统，第一推荐） ─────────────────────────────
    "enterprise-design": {
        "type": "light",
        "font_url": "https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap",
        "vars": """
            --bg-outer: #eef2f8;
            --bg-page: #ffffff;
            --text-primary: #1f2329;
            --text-secondary: #646a73;
            --font-display: 'Inter', 'PingFang SC', 'Hiragino Sans GB', sans-serif;
            --font-body: 'Inter', 'PingFang SC', 'Hiragino Sans GB', sans-serif;
            --accent: #207EFA;
            --accent-light: rgba(32,126,250,0.08);
            --border: #d8e6f5;
            --chart-colors: #207EFA,#12CF8B,#FCC036,#8558FF,#0AD4E1,#F8963D;
        """,
        "chart_colors": ["#207EFA", "#12CF8B", "#FCC036", "#8558FF", "#0AD4E1", "#F8963D", "#5A49C3", "#A2B8EF", "#4A588F"],
        "body_bg": "#eef2f8",
        "has_tabs": False,  # 企业设计主题不使用笔记本孔洞/侧Tab（专属 notebook-tabs）
    },
    # ── 商务简约（浅色，通用汇报） ────────────────────────────────────────────
    "light-business": {
        "type": "light",
        "font_url": "https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap",
        "vars": """
            --bg-outer: #e8edf5;
            --bg-page: #ffffff;
            --text-primary: #1e293b;
            --text-secondary: #64748b;
            --font-display: 'Inter', sans-serif;
            --font-body: 'Inter', sans-serif;
            --accent: #2563eb;
            --accent-light: rgba(37,99,235,0.08);
            --border: rgba(0,0,0,0.08);
            --chart-colors: #2563eb,#10b981,#f59e0b,#ef4444,#8b5cf6,#06b6d4;
        """,
        "chart_colors": ["#2563eb", "#10b981", "#f59e0b", "#ef4444", "#8b5cf6", "#06b6d4", "#84cc16", "#f97316"],
        "body_bg": "#e8edf5",
        "has_tabs": False,
    },
}


# ─── Markdown Parsing ─────────────────────────────────────────────────────────

# KPI 黑名单：这些字段名来自 Docs 元数据 frontmatter，不应被提取为 KPI
_KPI_BLACKLIST = re.compile(
    r'^(docid|docId|lastSync|lastsync|url|title|标题|来源|版本|版本号'
    r'|技术方案规范|规范版本|文档编号|编号|作者|author|created|updated|date|日期)',
    re.IGNORECASE
)


def _strip_frontmatter(md: str) -> str:
    """
    剥离 YAML frontmatter（--- ... --- 块）。
    同时清理 Docs 拉取时产生的 pull_cdp.py 元数据行
    （docId: xxx / title: "..." / url: ... / lastSync: ...）。
    清理控制字符（\x00-\x1f，换行符除外）。
    """
    # 清理控制字符（保留 \n \t）
    md = re.sub(r'[\x00-\x08\x0b-\x1f\x7f]', '', md)
    # 标准 YAML frontmatter 块
    md = re.sub(r'^---\s*\n.*?\n---\s*\n', '', md, count=1, flags=re.DOTALL)
    # 逐行过滤残留元数据键值行
    filtered = []
    meta_key = re.compile(
        r'^\s*(docId|docid|title|url|lastSync|lastsync)\s*:',
        re.IGNORECASE
    )
    for line in md.splitlines():
        if meta_key.match(line):
            continue
        filtered.append(line)
    return '\n'.join(filtered)


def _clean_cdp_markdown(md: str) -> str:
    """
    清理 pull_cdp.py 拉取的 Markdown 的常见噪声：
    1. 由大量 # 号组成的「分隔条/callout标题」行 → 提取真实内容作为 blockquote
       Docs 编辑器中的「高亮块/说明块」被 pull_cdp.py 导出为 ###### 超长标题
    2. 连续多个短段落（每行只有一个单元格内容）→ 尝试重建为 Markdown 表格
    """
    lines = md.splitlines()
    cleaned = []
    i = 0
    while i < len(lines):
        line = lines[i]
        # ── 1. 检测「callout/分隔条」行：以 ≥10 个 # 开头 ──────────────────
        callout_match = re.match(r'^#{6}\s+(#{10,}\s*)(.*)', line)
        if callout_match:
            content = callout_match.group(2).strip()
            content = re.sub(r'^#{6,}\s*', '', content)  # 去掉前导 # 号
            if content:
                cleaned.append(f'> 💡 {content}')
            i += 1
            continue
        # ── 2. 检测「由多个#填充的h6」行（如 ######  ######...） ────────────
        if re.match(r'^#{1,6}\s*#{8,}', line):
            content = re.sub(r'^#{1,6}\s*#{8,}\s*', '', line).strip()
            if content:
                cleaned.append(f'> 💡 {content}')
            i += 1
            continue
        cleaned.append(line)
        i += 1
    result = '\n'.join(cleaned)
    # ── 3. 散列段落重建为 Markdown 表格 ──────────────────────────────────────
    result = _rebuild_flat_tables(result)
    return result


def _rebuild_flat_tables(md: str) -> str:
    """
    Docs 导出的表格：每个单元格是独立段落（每行之间有空行）。
    本函数识别「含加粗列头的连续单行段落序列」并重建为 Markdown pipe 表格。

    算法：
    1. 把全文分成「段落块」（被空行分隔的连续内容块）
    2. 在连续的单行段落序列中寻找「加粗行集中区域」作为表头
    3. 表头必须有 ≥2 个加粗单元格（**...**），列数 N = 从加粗区起到序列末尾的连续加粗+非加粗相邻行
    4. 后续每 N 行为一个数据行，直到遇到标题/blockquote/多行段落/序列结束
    """
    # 把 MD 分成「段落块」（由空行分隔的连续内容块）
    para_blocks = []
    current = []
    for line in md.splitlines():
        if line.strip() == '':
            if current:
                para_blocks.append(current)
                current = []
        else:
            current.append(line)
    if current:
        para_blocks.append(current)

    def strip_bold(s):
        return re.sub(r'\*\*(.+?)\*\*', r'\1', s).strip()

    def is_heading_or_bq(block):
        s = block[0].strip() if block else ''
        return s.startswith('#') or s.startswith('>')

    def cells_to_pipe(cells):
        cleaned = [re.sub(r'<img[^>]*/>', '', strip_bold(c)).strip() for c in cells]
        return '| ' + ' | '.join(cleaned) + ' |'

    output_parts = []
    i = 0
    while i < len(para_blocks):
        block = para_blocks[i]

        # 标题/blockquote 块：直接输出
        if is_heading_or_bq(block):
            output_parts.append('\n'.join(block))
            i += 1
            continue

        # 多行块（非单行单元格）：直接输出
        if len(block) != 1:
            output_parts.append('\n'.join(block))
            i += 1
            continue

        # ── 检测：当前开始是否是「表格表头区」─────────────────────────────
        # 向后扫描，收集连续的单行段落
        j = i
        window = []
        while j < len(para_blocks):
            b = para_blocks[j]
            if is_heading_or_bq(b) or len(b) != 1:
                break
            window.append((j, b[0]))
            j += 1

        if len(window) < 4:
            # 连续单行段落不足4个，直接输出
            output_parts.append('\n'.join(block))
            i += 1
            continue

        # 在 window 中找「加粗连续段」
        bold_pos = [k for k, (_, s) in enumerate(window) if re.search(r'\*\*.+\*\*', s)]

        if len(bold_pos) < 2:
            # 加粗行不足2个，不是表格表头 → 只输出当前块
            output_parts.append('\n'.join(block))
            i += 1
            continue

        # 找最长的「连续加粗段」
        runs = []
        rs = bold_pos[0]; re_end = bold_pos[0]
        for k in bold_pos[1:]:
            if k == re_end + 1:
                re_end = k
            else:
                runs.append((rs, re_end))
                rs = k; re_end = k
        runs.append((rs, re_end))
        best_run_start, best_run_end = max(runs, key=lambda r: r[1] - r[0] + 1)

        # 向前扩展1列（表头第一列通常是标签列，不加粗，如「业务应用」）
        header_start = best_run_start
        if (header_start > 0
                and not re.search(r'\*\*.+\*\*', window[header_start - 1][1])
                and not window[header_start - 1][1].strip().startswith('#')):
            header_start -= 1

        # 确定列数：从 header_start 到连续加粗区结束位置
        n_cols = best_run_end - header_start + 1

        # 安全检查：列数必须在合理范围
        if not (2 <= n_cols <= 12):
            output_parts.append('\n'.join(block))
            i += 1
            continue

        # ── 有效表头：输出表头前的内容（作为普通段落）────────────────────
        for pre_idx in range(i, i + header_start):
            _, pre_line = window[pre_idx - i]
            if pre_line.strip():
                output_parts.append(pre_line)

        header_cells = [s for _, s in window[header_start: header_start + n_cols]]

        # ── 收集后续数据行（窗口内 + 后续同列数的单行段落块组）────────────
        remaining_window = [s for _, s in window[header_start + n_cols:]]
        # 还要继续收集窗口之外的单行段落
        extra_j = j  # j 已经是窗口结束后的下一个块
        extra_cells = []
        while extra_j < len(para_blocks):
            eb = para_blocks[extra_j]
            if is_heading_or_bq(eb) or len(eb) != 1:
                break
            extra_cells.append(eb[0])
            extra_j += 1

        all_data_cells = remaining_window + extra_cells

        # 按 n_cols 分组
        data_rows = []
        buf = []
        for cell in all_data_cells:
            buf.append(cell)
            if len(buf) == n_cols:
                data_rows.append(buf)
                buf = []
        # 末尾不足：补空格（至少有 n_cols-2 个才保留）
        if buf and len(buf) >= max(1, n_cols - 2):
            buf += [''] * (n_cols - len(buf))
            data_rows.append(buf)

        if data_rows:
            md_table = [cells_to_pipe(header_cells),
                        '| ' + ' | '.join(['---'] * n_cols) + ' |']
            for dr in data_rows:
                md_table.append(cells_to_pipe(dr))
            output_parts.append('\n'.join(md_table))
            # 跳过 window 内所有块 + extra 块
            i = extra_j
        else:
            # 没有数据行，仅输出表头（作为普通段落）
            output_parts.append(cells_to_pipe(header_cells))
            i = j

    return '\n\n'.join(output_parts)


def read_input(input_path: Path) -> str:
    """Read markdown or docx file, return markdown string"""
    suffix = input_path.suffix.lower()
    
    if suffix in ['.md', '.markdown', '.txt']:
        raw = input_path.read_text(encoding='utf-8')
        raw = _strip_frontmatter(raw)
        raw = _clean_cdp_markdown(raw)
        return raw
    
    elif suffix in ['.docx', '.doc']:
        try:
            import docx
            doc = docx.Document(str(input_path))
            lines = []
            for para in doc.paragraphs:
                style = para.style.name.lower()
                text = para.text.strip()
                if not text:
                    lines.append('')
                    continue
                if 'heading 1' in style:
                    lines.append(f'# {text}')
                elif 'heading 2' in style:
                    lines.append(f'## {text}')
                elif 'heading 3' in style:
                    lines.append(f'### {text}')
                elif 'list' in style:
                    lines.append(f'- {text}')
                else:
                    lines.append(text)
            return '\n'.join(lines)
        except ImportError:
            print("Error: python-docx not installed. Run: pip install python-docx")
            sys.exit(1)
    else:
        # Try to read as text
        return input_path.read_text(encoding='utf-8')


def extract_kpis(text: str) -> list:
    """Auto-detect KPI metrics from markdown text"""
    kpis = []
    seen = set()
    for line in text.split('\n'):
        # Pattern: Label: Value
        m = re.search(r'[*_]*([^：:\n<>|]{2,15})[*_]*[：:]\s*(\d[\d,\.]+)\s*(万|亿|个|件|次|人|PD|天|元|万元|%|％)?', line)
        if m:
            label = m.group(1).strip().strip('*_')
            value = m.group(2).replace(',', '')
            unit = m.group(3) or ''
            key = f"{label}:{value}"
            # 过滤元数据字段名
            if _KPI_BLACKLIST.match(label):
                continue
            # 过滤纯年份（4位数字且介于1990~2030）
            try:
                fv = float(value)
                if 1990 <= fv <= 2030 and not unit:
                    continue
            except ValueError:
                pass
            if key not in seen and len(label) <= 15:
                seen.add(key)
                try:
                    kpis.append({
                        'label': label,
                        'raw_value': float(value),
                        'unit': unit,
                        'display': f"{m.group(2)}{unit}",
                        'is_percent': unit in ['%', '％'],
                    })
                except ValueError:
                    pass
        if len(kpis) >= 6:
            break
    return kpis[:6]


def _try_parse_num(s: str):
    """Try to parse a string as float, return None on failure."""
    cleaned = re.sub(r'[,\uff0c\s]', '', str(s))
    cleaned = re.sub(r'[%\uff05\u4e07\u4ebf\u5143\u4e2a\u4eba\u6b21\u4ef6PD\u5929\u500dxX]+$', '', cleaned)
    try:
        return float(cleaned)
    except ValueError:
        return None


def _detect_col_types(data_rows: list, n_cols: int) -> list:
    """Return list of 'string'/'number'/'date' for each column."""
    date_p = re.compile(r'\d{4}[-/]\d{1,2}|\d{1,2}\u6708|\d{4}\u5e74|Q[1-4]')
    # 宽泛数字匹配：含%、万、亿、元等单位也算数字
    num_p = re.compile(r'^[+\-]?\d[\d,，\.]*\s*[%％万亿元个人次件PD天倍xX]?$')
    types = []
    for ci in range(n_cols):
        vals = [r[ci].strip() for r in data_rows if ci < len(r) and r[ci].strip()]
        if not vals:
            types.append('string')
            continue
        date_cnt = sum(1 for v in vals if date_p.search(v))
        num_cnt  = sum(1 for v in vals if num_p.match(v) or _try_parse_num(v) is not None)
        n = len(vals)
        if date_cnt >= n * 0.6:
            types.append('date')
        elif num_cnt >= n * 0.6:
            types.append('number')
        else:
            types.append('string')
    return types


def _col_is_percent(col_idx, data_rows):
    """判断某列是否为百分比列（所有值含%，或值域在0-100且单位语义是占比）"""
    raws = [str(r[col_idx]) for r in data_rows if col_idx < len(r) and str(r[col_idx]).strip()]
    if not raws:
        return False
    return all('%' in v or '％' in v for v in raws)


def _cols_same_unit(num_cols, headers):
    """
    判断多个数字列是否同量纲（可以堆叠/并排）。
    规则：若各列名中出现明显不同单位关键词（如万/元 vs % vs 次 vs 分），视为异量纲。
    只有所有列都是纯数量（人数、次数、件数）或都是百分比，才视为同量纲。
    """
    pct_keywords  = re.compile(r'%|占比|比例|率|比率')
    abs_keywords  = re.compile(r'人数|数量|人|次|件|个|金额|万|元|销售|分值|得分')
    pct_cols  = sum(1 for i in num_cols if i < len(headers) and pct_keywords.search(headers[i]))
    abs_cols  = sum(1 for i in num_cols if i < len(headers) and abs_keywords.search(headers[i]))
    # 两种都有 → 异量纲
    if pct_cols > 0 and abs_cols > 0:
        return False
    return True


def _infer_chart_type(headers, col_types, data_rows, label_col, num_cols):
    """
    语义驱动图表选型 — 扩展版决策树（支持13种图表类型）：

    优先级（从高到低）：
    1.  列名含"目标/计划/预算/达成" + 2数字列  → 差值图 (bar-diff)
    2.  有日期列/时间趋势词 + 多数字列          → 堆叠面积图 (area-stacked)
    3.  有日期列/时间趋势词 + 单数字列          → 折线图 (line)
    4.  列名含"漏斗/转化/阶段/流失"            → 漏斗图 (funnel)
    5.  列名含"瀑布/变化/增减" + 单数字列       → 瀑布图 (waterfall)
    6.  恰好2个数字列且均无字符串标签           → 散点图 (scatter)
    7.  恰好3个数字列且均无字符串标签           → 气泡图 (bubble)
    8.  列名含"性别/男/女"且数字列=2            → 蝴蝶图 (butterfly)
    9.  单数字列 + 值为比例 + ≤6类目            → 圆环图 (doughnut)
    10. 单数字列                               → 水平条形图 (bar-h)
    11. 多数字列 + 全是占比列 + 每行≈100        → 堆叠柱 (bar-stacked)
    12. 多数字列 + 列名为多维评分/能力 + ≤6类目 → 雷达图 (radar)
    13. 其余多数字列                            → 分组柱状图 (bar-grouped)
    """
    n_rows = len(data_rows)
    header_text = ' '.join(headers).lower()

    # ── 1. 差值图：单数字列，值有正有负（diverging bar）─────────────
    # 典型：同比变化、超额/缺口、正负偏差，数据本身含正负值
    diff_keywords = re.compile(r'变化|增长|增减|同比|环比|偏差|超额|缺口|diff|change|delta|growth|variance')
    if len(num_cols) == 1:
        vc_d = num_cols[0]
        vals_d = [_try_parse_num(r[vc_d]) for r in data_rows if vc_d < len(r)]
        vals_d = [v for v in vals_d if v is not None]
        has_pos = any(v > 0 for v in vals_d)
        has_neg = any(v < 0 for v in vals_d)
        if has_pos and has_neg and diff_keywords.search(header_text):
            return 'bar-diff'

    # ── 2. 箱型图：列名含 min/q1/median/q3/max 五列结构（优先于时间序列）
    box_col_names = ' '.join(h.lower() for h in headers)
    has_box_cols  = all(kw in box_col_names for kw in ['min', 'max', 'median']) or \
                    all(kw in box_col_names for kw in ['最小', '最大', '中位'])
    box_keywords  = re.compile(r'箱型|boxplot|四分位|whisker')
    if (has_box_cols or box_keywords.search(header_text)) and len(num_cols) >= 4:
        return 'boxplot'

    # ── 3. 热力图（关键词触发）：优先于时间序列
    heat_keywords = re.compile(r'热力|heatmap|heat|交叉|矩阵')
    if heat_keywords.search(header_text) and len(num_cols) >= 2:
        return 'heatmap'

    # ── 4 & 5. 时间序列：多数字列→堆叠面积图，单数字列→折线图 ──────────
    date_cols_t = [i for i, t in enumerate(col_types) if t == 'date']
    is_trend = bool(re.search(r'趋势|trend|年份|time|date|日期|时间', header_text))
    has_month_cols = bool(re.search(r'(?<![一二三四第])\d+月|^\d+月', header_text))
    if (date_cols_t or is_trend or has_month_cols) and num_cols:
        if len(num_cols) >= 2:
            return 'area-stacked'
        return 'line'

    # ── 6. 玫瑰图(polarArea)：列名含周期/方向/季节语义，单数字列 ─────────
    polar_keywords = re.compile(r'玫瑰|极坐标|风向|方位|周期|polar|rose|direction|season|季节')
    if polar_keywords.search(header_text) and len(num_cols) == 1:
        return 'polar'

    # ── 7. 漏斗图：列名含漏斗/转化语义 ──────────────────────────────────
    funnel_keywords = re.compile(r'漏斗|转化|阶段|流失|funnel|conversion|stage|step|步骤')
    if funnel_keywords.search(header_text) and len(num_cols) == 1:
        return 'funnel'

    # ── 8. 瀑布图：列名含变化/增减语义 ──────────────────────────────────
    waterfall_keywords = re.compile(r'瀑布|变化|增减|增加|减少|waterfall|delta|change|diff')
    if waterfall_keywords.search(header_text) and len(num_cols) == 1:
        return 'waterfall'

    # ── 9. 散点图：恰好2个数字列，无字符串标签列 ─────────────────────────
    str_cols_count = sum(1 for t in col_types if t == 'string')
    if len(num_cols) == 2 and str_cols_count == 0:
        return 'scatter'

    # ── 10. 气泡图：恰好3个数字列，无字符串标签列 ───────────────────────
    if len(num_cols) == 3 and str_cols_count == 0:
        return 'bubble'

    # ── 11. 蝴蝶图：含性别/双向对比语义，且恰好2个数字列 ────────────────
    butterfly_keywords = re.compile(r'性别|男|女|butterfly|gender|male|female|双向')
    if butterfly_keywords.search(header_text) and len(num_cols) == 2:
        return 'butterfly'

    # ── 12 & 13. 单数字列 ────────────────────────────────────────────────
    if len(num_cols) == 1:
        vc    = num_cols[0]
        vals  = [_try_parse_num(r[vc]) for r in data_rows if vc < len(r)]
        raws  = [r[vc] for r in data_rows if vc < len(r)]
        total = sum(v for v in vals if v is not None)
        is_ratio = (
            all('%' in str(rw) or '％' in str(rw) for rw in raws if rw is not None)
            or (all(0 <= (_try_parse_num(rw) or 0) <= 100 for rw in raws if rw is not None) and 85 <= total <= 115)
        )
        if is_ratio and n_rows <= 6:
            return 'doughnut'
        return 'bar-h'

    # ── 14 & 15 & 16. 多数字列 ───────────────────────────────────────────
    if len(num_cols) >= 2:
        all_pct = all(_col_is_percent(vc, data_rows) for vc in num_cols)
        if all_pct:
            row_totals = [sum(_try_parse_num(r[c]) or 0 for c in num_cols if c < len(r)) for r in data_rows]
            if all(85 <= t <= 115 for t in row_totals):
                return 'bar-stacked'
        radar_keywords = re.compile(r'评分|得分|指数|能力|维度|素质|指标|score|index|rating|dimension')
        if bool(radar_keywords.search(header_text)) and n_rows <= 6:
            return 'radar'
        # ── 热力图结构触发：≥5个数字列 + 1个字符串列（典型矩阵形态）
        str_only_cols = [i for i, t in enumerate(col_types) if t == 'string']
        if len(num_cols) >= 5 and len(str_only_cols) == 1:
            return 'heatmap'
        return 'bar-grouped'

    return 'bar-h'


def extract_tables(html_content: str, chart_colors: list) -> tuple:
    """
    提取 HTML 中所有表格，为每个可图表化的表格生成图表 HTML 片段，
    直接插入到原表格后方（随文流动，不破坏叙事顺序）。
    返回: (processed_html, charts_js)
    """
    if not BeautifulSoup:
        return html_content, ""

    soup = BeautifulSoup(html_content, 'html.parser')
    charts_js = ""
    chart_idx = 0

    for table in soup.find_all('table'):
        rows = table.find_all('tr')
        if len(rows) < 2:
            continue

        header_cells = rows[0].find_all(['th', 'td'])
        headers = [c.get_text(strip=True) for c in header_cells]
        if len(headers) < 2:
            continue

        data_rows = []
        for row in rows[1:]:
            cells = row.find_all(['th', 'td'])
            data_rows.append([c.get_text(strip=True) for c in cells])
        if not data_rows:
            continue

        # 列数 > 10 或行数 > 50 → 不做图表（原为 >8，放宽到 >10 以支持多列分析表）
        if len(headers) > 10 or len(data_rows) > 50:
            continue

        col_types = _detect_col_types(data_rows, len(headers))
        str_cols  = [i for i, t in enumerate(col_types) if t == 'string']
        num_cols  = [i for i, t in enumerate(col_types) if t == 'number']
        date_cols = [i for i, t in enumerate(col_types) if t == 'date']

        if not num_cols or len(data_rows) < 2:
            continue

        label_col = str_cols[0] if str_cols else (date_cols[0] if date_cols else 0)
        chart_type = _infer_chart_type(headers, col_types, data_rows, label_col, num_cols)

        chart_id = f"tbl_chart_{chart_idx}"
        chart_idx += 1

        labels = [r[label_col] if label_col < len(r) else '' for r in data_rows]

        # ── 玫瑰图(polarArea)：周期/方向/季节性数据 ──────────────────────────
        if chart_type == 'polar':
            vc   = num_cols[0]
            vals = [_try_parse_num(r[vc]) if vc < len(r) else 0 for r in data_rows]
            vals = [v if v is not None else 0 for v in vals]
            bg   = json.dumps([chart_colors[i % len(chart_colors)] + 'cc' for i in range(len(vals))])
            border = json.dumps([chart_colors[i % len(chart_colors)] for i in range(len(vals))])
            datasets_str = (
                f'[{{data:{json.dumps(vals)},backgroundColor:{bg},'
                f'borderColor:{border},borderWidth:1}}]'
            )
            charts_js += f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'polarArea',
        data: {{labels:{json.dumps(labels)},datasets:{datasets_str}}},
        options: {{
            responsive:true, maintainAspectRatio:false,
            plugins:{{legend:{{display:true,position:'right'}},tooltip:TOOLTIP_STYLE}},
            scales:{{r:{{grid:{{color:GRID_COLOR}},ticks:{{display:false}}}}}}
        }}
    }});"""
            vc_h = headers[vc] if vc < len(headers) else ''
            chart_block = BeautifulSoup(
                f'<div class="chart-card" style="margin-top:0.75rem;margin-bottom:1.5rem">'
                f'<div class="chart-title">{vc_h}</div>'
                f'<div class="chart-wrap" style="height:clamp(220px,26vh,320px)">'
                f'<canvas id="{chart_id}"></canvas></div></div>',
                'html.parser'
            )
            table.insert_after(chart_block)
            continue

        # ── 热力图(heatmap)：SVG 网格色块，列名=X轴，行名=Y轴 ────────────────
        if chart_type == 'heatmap':
            # 取所有字符串列为行标签，所有数字列为X轴类目
            row_labels = [r[label_col] if label_col < len(r) else '' for r in data_rows]
            col_labels = [headers[vc] for vc in num_cols if vc < len(headers)]
            # 收集所有值用于色阶
            all_vals = []
            grid = []
            for r in data_rows:
                row_vals = [_try_parse_num(r[vc]) if vc < len(r) else 0 for vc in num_cols]
                row_vals = [v if v is not None else 0 for v in row_vals]
                grid.append(row_vals)
                all_vals.extend(row_vals)
            v_min, v_max = min(all_vals), max(all_vals)
            v_range = v_max - v_min if v_max != v_min else 1
            # SVG 参数
            cell_w, cell_h = 60, 36
            pad_left, pad_top = 90, 32
            svg_w = pad_left + len(col_labels) * cell_w + 10
            svg_h = pad_top + len(row_labels) * cell_h + 10
            base_c = chart_colors[0]  # 取主题第1色做色阶基色
            cells_svg = []
            # 列标题
            for ci, cl in enumerate(col_labels):
                x = pad_left + ci * cell_w + cell_w // 2
                cells_svg.append(
                    f'<text x="{x}" y="{pad_top - 6}" text-anchor="middle" '
                    f'font-size="11" fill="currentColor" opacity="0.7">{cl}</text>'
                )
            # 行标题 + 色块
            for ri, (rl, row_vals) in enumerate(zip(row_labels, grid)):
                y = pad_top + ri * cell_h
                cells_svg.append(
                    f'<text x="{pad_left - 6}" y="{y + cell_h * 0.65:.0f}" '
                    f'text-anchor="end" font-size="11" fill="currentColor" opacity="0.7">{rl}</text>'
                )
                for ci, v in enumerate(row_vals):
                    t = (v - v_min) / v_range  # 0~1
                    alpha = f'{int(20 + t * 220):02x}'
                    x = pad_left + ci * cell_w
                    cells_svg.append(
                        f'<rect x="{x}" y="{y}" width="{cell_w - 2}" height="{cell_h - 2}" '
                        f'rx="3" fill="{base_c}{alpha}"/>'
                    )
                    txt_c = '#fff' if t > 0.5 else 'currentColor'
                    display_v = int(v) if v == int(v) else round(v, 1)
                    cells_svg.append(
                        f'<text x="{x + cell_w // 2}" y="{y + cell_h * 0.65:.0f}" '
                        f'text-anchor="middle" font-size="11" fill="{txt_c}">{display_v}</text>'
                    )
            svg_tag = (
                f'<svg viewBox="0 0 {svg_w} {svg_h}" width="100%" '
                f'style="display:block;margin:0.5rem auto;max-height:400px;color:inherit">'
                f'{"".join(cells_svg)}</svg>'
            )
            title_text = ' / '.join(col_labels[:3]) + ('...' if len(col_labels) > 3 else '')
            heatmap_block = BeautifulSoup(
                f'<div class="chart-card" style="margin-top:0.75rem;margin-bottom:1.5rem;padding:1rem">'
                f'<div class="chart-title">{title_text}</div>{svg_tag}</div>',
                'html.parser'
            )
            table.insert_after(heatmap_block)
            continue

        # ── 箱型图(boxplot)：SVG 自定义，识别 min/q1/median/q3/max 列 ─────────
        if chart_type == 'boxplot':
            # 找 min/q1/median/q3/max 对应列索引
            def _find_col(keywords, hdrs, num_c):
                for ki in keywords:
                    for ci in num_c:
                        if ci < len(hdrs) and ki in hdrs[ci].lower():
                            return ci
                return None
            ci_min    = _find_col(['min', '最小'], headers, num_cols)
            ci_q1     = _find_col(['q1', '25'], headers, num_cols)
            ci_med    = _find_col(['median', 'med', '中位', '中值'], headers, num_cols)
            ci_q3     = _find_col(['q3', '75'], headers, num_cols)
            ci_max    = _find_col(['max', '最大'], headers, num_cols)
            # 若找不到命名列，按数字列顺序分配（≥5列）
            if None in (ci_min, ci_q1, ci_med, ci_q3, ci_max) and len(num_cols) >= 5:
                ci_min, ci_q1, ci_med, ci_q3, ci_max = num_cols[:5]
            _boxplot_drawn = False
            if None not in (ci_min, ci_q1, ci_med, ci_q3, ci_max):
                # ── SVG 坐标系：与柱状图对齐，用 viewBox 保持比例自适应 ──
                # 逻辑宽度固定 500（与热力图等 SVG 对齐），行高按行数动态分配
                n_rows_bp = len(data_rows)
                vb_w      = 500                          # viewBox 逻辑宽度
                row_h_bp  = max(40, min(60, 240 // max(n_rows_bp, 1)))  # 行高 40-60
                pad_l_bp  = 110                          # 左侧标签区
                pad_t_bp  = 16                           # 顶部留白
                pad_b_bp  = 20                           # 底部留白
                bar_w_bp  = vb_w - pad_l_bp - 24        # 箱须区宽度
                vb_h      = pad_t_bp + n_rows_bp * row_h_bp + pad_b_bp

                # 全局数值范围
                all_bp_vals = []
                for r in data_rows:
                    for ci in (ci_min, ci_q1, ci_med, ci_q3, ci_max):
                        v = _try_parse_num(r[ci]) if ci < len(r) else None
                        if v is not None:
                            all_bp_vals.append(v)
                g_min_bp = min(all_bp_vals)
                g_max_bp = max(all_bp_vals)
                g_rng_bp = g_max_bp - g_min_bp if g_max_bp != g_min_bp else 1

                def _xbp(v):
                    return pad_l_bp + (v - g_min_bp) / g_rng_bp * bar_w_bp

                # X 轴刻度（约 4 个）
                tick_step = g_rng_bp / 4
                ticks = [g_min_bp + tick_step * i for i in range(5)]

                items_bp = []
                # X 轴底线
                axis_y = pad_t_bp + n_rows_bp * row_h_bp + 6
                items_bp.append(
                    f'<line x1="{pad_l_bp}" y1="{axis_y}" '
                    f'x2="{pad_l_bp + bar_w_bp}" y2="{axis_y}" '
                    f'stroke="currentColor" opacity="0.2" stroke-width="1"/>'
                )
                # X 轴刻度文字
                for tv in ticks:
                    tx = _xbp(tv)
                    display_tv = int(tv) if tv == int(tv) else round(tv, 1)
                    items_bp.append(
                        f'<line x1="{tx:.1f}" y1="{axis_y}" x2="{tx:.1f}" y2="{axis_y + 4}" '
                        f'stroke="currentColor" opacity="0.25" stroke-width="1"/>'
                    )
                    items_bp.append(
                        f'<text x="{tx:.1f}" y="{axis_y + 13}" text-anchor="middle" '
                        f'font-size="10" fill="currentColor" opacity="0.45">{display_tv}</text>'
                    )

                for ri, r in enumerate(data_rows):
                    rl = r[label_col] if label_col < len(r) else f'行{ri+1}'
                    vm  = _try_parse_num(r[ci_min]) if ci_min < len(r) else None
                    vq1 = _try_parse_num(r[ci_q1])  if ci_q1  < len(r) else None
                    vmd = _try_parse_num(r[ci_med]) if ci_med < len(r) else None
                    vq3 = _try_parse_num(r[ci_q3])  if ci_q3  < len(r) else None
                    vmx = _try_parse_num(r[ci_max]) if ci_max < len(r) else None
                    if None in (vm, vq1, vmd, vq3, vmx):
                        continue
                    cy  = pad_t_bp + ri * row_h_bp + row_h_bp // 2
                    bh  = row_h_bp * 0.46          # 箱体高度占行高 46%
                    c   = chart_colors[ri % len(chart_colors)]
                    # 行标签 — font-size 与 .chart-title 同量级（12px 等比 viewBox）
                    items_bp.append(
                        f'<text x="{pad_l_bp - 8}" y="{cy + 4}" text-anchor="end" '
                        f'font-size="12" fill="currentColor" opacity="0.85">{rl}</text>'
                    )
                    # 背景网格线（淡）
                    items_bp.append(
                        f'<line x1="{pad_l_bp}" y1="{cy}" '
                        f'x2="{pad_l_bp + bar_w_bp}" y2="{cy}" '
                        f'stroke="currentColor" opacity="0.06" stroke-width="{row_h_bp * 0.9:.0f}"/>'
                    )
                    # Whisker 横线
                    items_bp.append(
                        f'<line x1="{_xbp(vm):.1f}" y1="{cy}" '
                        f'x2="{_xbp(vmx):.1f}" y2="{cy}" '
                        f'stroke="{c}" stroke-width="1.5" opacity="0.55"/>'
                    )
                    # 须端竖线
                    cap_h = bh * 0.45
                    for vx in (vm, vmx):
                        items_bp.append(
                            f'<line x1="{_xbp(vx):.1f}" y1="{cy - cap_h:.1f}" '
                            f'x2="{_xbp(vx):.1f}" y2="{cy + cap_h:.1f}" '
                            f'stroke="{c}" stroke-width="1.5"/>'
                        )
                    # 箱体（Q1–Q3）
                    bx_bp = _xbp(vq1)
                    bw_bp = _xbp(vq3) - bx_bp
                    items_bp.append(
                        f'<rect x="{bx_bp:.1f}" y="{cy - bh / 2:.1f}" '
                        f'width="{max(bw_bp, 2):.1f}" height="{bh:.1f}" '
                        f'fill="{c}33" stroke="{c}" stroke-width="1.5" rx="3"/>'
                    )
                    # 中位线
                    mx_bp = _xbp(vmd)
                    items_bp.append(
                        f'<line x1="{mx_bp:.1f}" y1="{cy - bh / 2:.1f}" '
                        f'x2="{mx_bp:.1f}" y2="{cy + bh / 2:.1f}" '
                        f'stroke="{c}" stroke-width="2.5"/>'
                    )
                    # ── 精确 hit-area：6 个独立区域，每个只展示对应的一条数据 ──
                    fmt = lambda v: int(v) if v == int(v) else round(v, 2)
                    hit_h   = row_h_bp           # hit 区整行高
                    hit_y   = cy - hit_h / 2
                    # whisker 区宽度（左须：min~Q1边，右须：Q3边~max），各加 4px 容差
                    tol = 4
                    # 1. 左须（min）
                    lw_x = _xbp(vm) - tol
                    lw_w = max(_xbp(vq1) - _xbp(vm) - tol, 6)
                    # 2. Q1 边（箱左）
                    q1_x = _xbp(vq1) - tol
                    q1_w = max((_xbp(vmd) - _xbp(vq1)) / 2, 6)
                    # 3. 中位线
                    med_x = _xbp(vmd) - 6
                    med_w = 12
                    # 4. Q3 边（箱右）
                    q3_x = _xbp(vmd) + (_xbp(vq3) - _xbp(vmd)) / 2
                    q3_w = max(_xbp(vq3) - q3_x + tol, 6)
                    # 5. 右须（max）
                    rw_x = _xbp(vq3) + tol
                    rw_w = max(_xbp(vmx) - _xbp(vq3) - tol, 6)
                    zones = [
                        (lw_x, lw_w, 'min',    f'最小值  {fmt(vm)}',   c),
                        (q1_x, q1_w, 'q1',     f'Q1 (25%)  {fmt(vq1)}', c),
                        (med_x, med_w, 'med',  f'中位数  {fmt(vmd)}',   c),
                        (q3_x, q3_w, 'q3',     f'Q3 (75%)  {fmt(vq3)}', c),
                        (rw_x, rw_w, 'max',    f'最大值  {fmt(vmx)}',   c),
                    ]
                    for zx, zw, zkey, zlabel, zc in zones:
                        items_bp.append(
                            f'<rect class="bp-hit" '
                            f'x="{zx:.1f}" y="{hit_y:.1f}" '
                            f'width="{zw:.1f}" height="{hit_h}" '
                            f'fill="transparent" style="cursor:crosshair" '
                            f'data-key="{zkey}" data-val="{zlabel}" data-color="{zc}"/>'
                        )

                # ── Tooltip div id（每个箱型图唯一）──
                tip_id = f'bp_tip_{chart_id}'
                inline_js = f"""
<script>
(function(){{
  var svg = document.getElementById('{chart_id}_svg');
  if(!svg) return;
  var tip = document.getElementById('{tip_id}');
  svg.querySelectorAll('.bp-hit').forEach(function(el){{
    el.addEventListener('mouseenter', function(e){{
      var d = el.dataset;
      tip.innerHTML =
        '<span style="display:inline-block;width:8px;height:8px;border-radius:50%;background:'+d.color+';margin-right:6px;vertical-align:middle"></span>'+
        '<span style="font-size:0.8rem;font-weight:600;vertical-align:middle">'+d.val+'</span>';
      tip.style.display = 'block';
    }});
    el.addEventListener('mousemove', function(e){{
      var box = svg.closest('.chart-wrap').getBoundingClientRect();
      var x = e.clientX - box.left + 14;
      var y = e.clientY - box.top - 18;
      if(x + 180 > box.width) x = e.clientX - box.left - 190;
      tip.style.left = x + 'px';
      tip.style.top  = y + 'px';
    }});
    el.addEventListener('mouseleave', function(){{
      tip.style.display = 'none';
    }});
  }});
}})();
</script>"""

                # 动态容器高度：与柱状图 clamp 策略对齐
                chart_h_bp = f'clamp({max(160, n_rows_bp * 44)}px,{max(20, n_rows_bp * 6)}vh,{min(480, n_rows_bp * 64)}px)'
                svg_tag_box = (
                    f'<svg id="{chart_id}_svg" viewBox="0 0 {vb_w} {vb_h}" preserveAspectRatio="none" '
                    f'width="100%" height="100%" '
                    f'style="display:block;overflow:visible;color:inherit">'
                    f'{"".join(items_bp)}</svg>'
                )
                # Tooltip 浮层（绝对定位在 chart-card 内）
                tip_style = (
                    'position:absolute;display:none;pointer-events:none;z-index:99;'
                    'background:rgba(20,24,36,0.93);border:1px solid rgba(255,255,255,0.1);'
                    'border-radius:8px;padding:10px 14px;color:#e8eaf0;'
                    'box-shadow:0 4px 16px rgba(0,0,0,0.4);min-width:140px;'
                    'backdrop-filter:blur(6px);'
                )
                title_bp = headers[label_col] if label_col < len(headers) else '分布箱型图'
                box_block = BeautifulSoup(
                    f'<div class="chart-card" style="margin-top:0.75rem;margin-bottom:1.5rem;position:relative">'
                    f'<div class="chart-title">{title_bp} 分布</div>'
                    f'<div class="chart-wrap" style="height:{chart_h_bp};position:relative">'
                    f'{svg_tag_box}</div>'
                    f'<div id="{tip_id}" style="{tip_style}"></div>'
                    f'{inline_js}</div>',
                    'html.parser'
                )
                table.insert_after(box_block)
                continue  # boxplot SVG 绘制成功，跳到下一张表

            # 箱型图降级：无法识别列结构，改用分组柱状图（下面统一处理）
            if chart_type != 'bar-grouped':
                continue  # boxplot 成功绘制，跳到下一张表

        # ── 堆叠面积图：时间/趋势 + 多数字列 ────────────────────────────────
        if chart_type == 'area-stacked':
            datasets_parts = []
            for di, vc in enumerate(num_cols):
                col_label = headers[vc] if vc < len(headers) else f'列{vc+1}'
                vals = [_try_parse_num(r[vc]) if vc < len(r) else 0 for r in data_rows]
                vals = [v if v is not None else 0 for v in vals]
                c = chart_colors[di % len(chart_colors)]
                datasets_parts.append(
                    f'{{label:{json.dumps(col_label)},data:{json.dumps(vals)},'
                    f'borderColor:{json.dumps(c)},backgroundColor:{json.dumps(c+"4d")},'
                    f'fill:true,tension:0.4,pointRadius:3,borderWidth:2}}'
                )
            chart_h = 'clamp(200px,24vh,300px)'
            charts_js += f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'line',
        data: {{labels:{json.dumps(labels)},datasets:[{','.join(datasets_parts)}]}},
        options: {{
            responsive:true, maintainAspectRatio:false,
            plugins:{{legend:{{display:true}},tooltip:TOOLTIP_STYLE}},
            scales:{{
                x:{{grid:{{display:false}}}},
                y:{{stacked:true,grid:{{color:GRID_COLOR}}}}
            }}
        }}
    }});"""
            chart_title_text = ' / '.join(headers[vc] for vc in num_cols if vc < len(headers))
            chart_block = BeautifulSoup(
                f'<div class="chart-card" style="margin-top:0.75rem;margin-bottom:1.5rem">'
                f'<div class="chart-title">{chart_title_text}</div>'
                f'<div class="chart-wrap" style="height:{chart_h}">'
                f'<canvas id="{chart_id}"></canvas></div></div>',
                'html.parser'
            )
            table.insert_after(chart_block)
            continue

        # ── 差值图：目标 vs 实际，正差绿/负差红 ────────────────────────────────
        if chart_type == 'bar-diff':
            # ── Diverging bar：水平方向，正值右延，负值左延，中心轴=0 ──
            vc_d = num_cols[0]
            vals_d = [_try_parse_num(r[vc_d]) if vc_d < len(r) else 0 for r in data_rows]
            vals_d = [v if v is not None else 0 for v in vals_d]
            col_name = headers[vc_d] if vc_d < len(headers) else '变化值'
            pos_c = chart_colors[1] if len(chart_colors) > 1 else chart_colors[0]
            neg_c = chart_colors[3] if len(chart_colors) > 3 else chart_colors[-1]
            bar_colors = [pos_c if v >= 0 else neg_c for v in vals_d]
            datasets_str = (
                f'[{{label:{json.dumps(col_name)},data:{json.dumps(vals_d)},'
                f'backgroundColor:{json.dumps(bar_colors)},'
                f'borderRadius:3,borderSkipped:false}}]'
            )
            n_rows_d = len(data_rows)
            chart_h = f'{n_rows_d * 34 + 60}px' if n_rows_d > 6 else f'clamp(180px,{n_rows_d * 5 + 14}vh,320px)'
            charts_js += f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bar',
        data: {{labels:{json.dumps(labels)},datasets:{datasets_str}}},
        options: {{
            responsive:true, maintainAspectRatio:false,
            indexAxis:'y',
            plugins:{{legend:{{display:false}},tooltip:TOOLTIP_STYLE}},
            scales:{{
                x:{{grid:{{color:GRID_COLOR}},ticks:{{color:'rgba(255,255,255,0.5)'}}}},
                y:{{grid:{{display:false}}}}
            }}
        }}
    }});"""
            title_d = headers[label_col] if label_col < len(headers) else col_name
            chart_block = BeautifulSoup(
                f'<div class="chart-card" style="margin-top:0.75rem;margin-bottom:1.5rem">'
                f'<div class="chart-title">{title_d}</div>'
                f'<div class="chart-wrap" style="height:{chart_h}">'
                f'<canvas id="{chart_id}"></canvas></div></div>',
                'html.parser'
            )
            table.insert_after(chart_block)
            continue

        # ── 漏斗图：纯 SVG 渲染，不用 Chart.js ──────────────────────────
        if chart_type == 'funnel':
            vc    = num_cols[0]
            vals  = [_try_parse_num(r[vc]) if vc < len(r) else 0 for r in data_rows]
            vals  = [v if v is not None else 0 for v in vals]
            mx    = max(vals) if vals else 1
            n     = len(vals)
            # SVG 梯形漏斗：每段上边宽=上一段的下边宽，形成连续收窄效果
            # 宽度以百分比计，第i段：上边宽=vals[i]/mx*100，下边宽=vals[i+1]/mx*100（最后一段下边=同上）
            seg_h   = 52       # 每段梯形高度 px
            gap     = 3        # 段间距 px
            svg_h   = n * seg_h + (n - 1) * gap + 4
            vb_w    = 600      # viewBox 宽度（逻辑单位）
            cx      = vb_w / 2
            widths  = [val / mx * vb_w * 0.92 for val in vals]  # 每段中心宽度
            polys   = []
            labels_svg = []
            for i in range(n):
                top_w   = widths[i]
                bot_w   = widths[i + 1] if i + 1 < n else widths[i] * 0.88
                y_top   = i * (seg_h + gap)
                y_bot   = y_top + seg_h
                c       = chart_colors[i % len(chart_colors)]
                pts     = (f'{cx - top_w/2:.1f},{y_top} {cx + top_w/2:.1f},{y_top} '
                           f'{cx + bot_w/2:.1f},{y_bot} {cx - bot_w/2:.1f},{y_bot}')
                polys.append(f'<polygon points="{pts}" fill="{c}" opacity="0.92"/>')
                # 转化率标注（非首段）
                if i > 0 and vals[0]:
                    rate = f'{vals[i]/vals[0]*100:.1f}%'
                else:
                    rate = ''
                lbl_val = labels[i] if i < len(labels) else ''
                raw_val = int(vals[i]) if vals[i] == int(vals[i]) else vals[i]
                mid_y   = y_top + seg_h * 0.58
                labels_svg.append(
                    f'<text x="{cx}" y="{mid_y:.1f}" text-anchor="middle" '
                    f'font-size="13" font-weight="600" fill="#fff" font-family="sans-serif">'
                    f'{lbl_val}: {raw_val}'
                    f'{"  (" + rate + ")" if rate else ""}</text>'
                )
            svg_content = ''.join(polys) + ''.join(labels_svg)
            svg_tag = (
                f'<svg viewBox="0 0 {vb_w} {svg_h}" width="100%" '
                f'style="display:block;margin:0.5rem auto;max-height:320px">'
                f'{svg_content}</svg>'
            )
            funnel_block = BeautifulSoup(
                f'<div class="chart-card" style="margin-top:0.75rem;margin-bottom:1.5rem;padding:1rem">'
                f'<div class="chart-title">{headers[vc] if vc < len(headers) else "漏斗图"}</div>'
                f'{svg_tag}</div>',
                'html.parser'
            )
            table.insert_after(funnel_block)
            continue

        # ── 瀑布图：使用 Chart.js 浮动柱状图模拟 ────────────────────────────
        if chart_type == 'waterfall':
            vc   = num_cols[0]
            vals = [_try_parse_num(r[vc]) if vc < len(r) else 0 for r in data_rows]
            vals = [v if v is not None else 0 for v in vals]
            # 计算浮动起点和实际值
            # 颜色规则：首尾（绝对值锚点）用中性灰蓝，中间正变化用绿色，负变化用红色
            running = 0
            bases, bars, colors_wf = [], [], []
            total_rows = len(vals)
            neutral_c = chart_colors[0]                                          # 首尾：主题第1色（绝对值锚点）
            pos_c     = chart_colors[1] if len(chart_colors) > 1 else chart_colors[0]  # 正变化：主题第2色
            neg_c     = chart_colors[3] if len(chart_colors) > 3 else chart_colors[-1] # 负变化：主题第4色
            for idx, v in enumerate(vals):
                is_anchor = (idx == 0 or idx == total_rows - 1)
                if is_anchor:
                    # 首行/末行：从0开始，高度等于绝对值（合计锚点柱）
                    bases.append(0)
                    bars.append(abs(v))
                    colors_wf.append(neutral_c)
                else:
                    # 中间变化行：悬浮在累计值上
                    bases.append(min(running, running + v))
                    bars.append(abs(v))
                    colors_wf.append(pos_c if v >= 0 else neg_c)
                running += v
            datasets_str = (
                f'[{{label:"基础",data:{json.dumps(bases)},backgroundColor:"rgba(0,0,0,0)",'
                f'borderWidth:0,borderSkipped:false}},'
                f'{{label:"变化",data:{json.dumps(bars)},backgroundColor:{json.dumps(colors_wf)},'
                f'borderRadius:4,borderSkipped:false}}]'
            )
            chart_h = f'{len(data_rows) * 40 + 60}px' if len(data_rows) > 6 else 'clamp(180px,22vh,280px)'
            charts_js += f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bar',
        data: {{labels:{json.dumps(labels)},datasets:{datasets_str}}},
        options: {{
            responsive:true, maintainAspectRatio:false,
            plugins:{{legend:{{display:false}},tooltip:{{...TOOLTIP_STYLE,callbacks:{{
                label: function(ctx) {{
                    if(ctx.datasetIndex===0) return null;
                    return ' ' + {json.dumps(vals)}[ctx.dataIndex];
                }}
            }}}}}},
            scales:{{x:{{stacked:true,grid:{{display:false}}}},y:{{stacked:true,grid:{{color:GRID_COLOR}}}}}}
        }}
    }});"""
            title_tag = f'<div class="chart-title">{headers[vc] if vc < len(headers) else "瀑布图"}</div>'
            chart_block = BeautifulSoup(
                f'<div class="chart-card" style="margin-top:0.75rem;margin-bottom:1.5rem">'
                f'{title_tag}'
                f'<div class="chart-wrap" style="height:{chart_h}">'
                f'<canvas id="{chart_id}"></canvas></div></div>',
                'html.parser'
            )
            table.insert_after(chart_block)
            continue

        # ── 散点图：{x, y} 格式数据，无标签列 ────────────────────────────────
        if chart_type == 'scatter':
            xc, yc = num_cols[0], num_cols[1]
            points = []
            for r in data_rows:
                x = _try_parse_num(r[xc]) if xc < len(r) else None
                y = _try_parse_num(r[yc]) if yc < len(r) else None
                if x is not None and y is not None:
                    points.append({'x': x, 'y': y})
            xh = headers[xc] if xc < len(headers) else 'X'
            yh = headers[yc] if yc < len(headers) else 'Y'
            datasets_str = (
                f'[{{label:"{xh} vs {yh}",data:{json.dumps(points)},'
                f'backgroundColor:"{chart_colors[0]}b3",'
                f'pointRadius:6,pointHoverRadius:9}}]'
            )
            charts_js += f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'scatter',
        data: {{datasets:{datasets_str}}},
        options: {{
            responsive:true, maintainAspectRatio:false,
            plugins:{{legend:{{display:false}},tooltip:{{...TOOLTIP_STYLE,callbacks:{{
                label: ctx => ` {xh}: ${{ctx.parsed.x}}, {yh}: ${{ctx.parsed.y}}`
            }}}}}},
            scales:{{
                x:{{title:{{display:true,text:"{xh}",color:TEXT_COLOR}},grid:{{color:GRID_COLOR}}}},
                y:{{title:{{display:true,text:"{yh}",color:TEXT_COLOR}},grid:{{color:GRID_COLOR}}}}
            }}
        }}
    }});"""
            chart_block = BeautifulSoup(
                f'<div class="chart-card" style="margin-top:0.75rem;margin-bottom:1.5rem">'
                f'<div class="chart-title">{xh} vs {yh}</div>'
                f'<div class="chart-wrap" style="height:clamp(200px,24vh,300px)">'
                f'<canvas id="{chart_id}"></canvas></div></div>',
                'html.parser'
            )
            table.insert_after(chart_block)
            continue

        # ── 气泡图：{x, y, r} 格式，第3列映射为气泡半径 ─────────────────────
        if chart_type == 'bubble':
            xc, yc, rc = num_cols[0], num_cols[1], num_cols[2]
            r_vals = [_try_parse_num(r[rc]) for r in data_rows if rc < len(r)]
            r_vals_clean = [v for v in r_vals if v is not None]
            r_max = max(r_vals_clean) if r_vals_clean else 1
            points = []
            for row in data_rows:
                x = _try_parse_num(row[xc]) if xc < len(row) else None
                y = _try_parse_num(row[yc]) if yc < len(row) else None
                rv = _try_parse_num(row[rc]) if rc < len(row) else None
                if x is not None and y is not None:
                    r_norm = max(4, int((rv or 0) / r_max * 28))
                    points.append({'x': x, 'y': y, 'r': r_norm})
            xh = headers[xc] if xc < len(headers) else 'X'
            yh = headers[yc] if yc < len(headers) else 'Y'
            rh = headers[rc] if rc < len(headers) else 'R'
            datasets_str = (
                f'[{{label:"{xh}",data:{json.dumps(points)},'
                f'backgroundColor:"{chart_colors[0]}99",'
                f'borderColor:"{chart_colors[0]}"}}]'
            )
            charts_js += f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bubble',
        data: {{datasets:{datasets_str}}},
        options: {{
            responsive:true, maintainAspectRatio:false,
            plugins:{{legend:{{display:false}},tooltip:{{...TOOLTIP_STYLE,callbacks:{{
                label: ctx => ` {xh}: ${{ctx.raw.x}}, {yh}: ${{ctx.raw.y}}, {rh}: ${{ctx.raw.r}}`
            }}}}}},
            scales:{{
                x:{{title:{{display:true,text:"{xh}",color:TEXT_COLOR}},grid:{{color:GRID_COLOR}}}},
                y:{{title:{{display:true,text:"{yh}",color:TEXT_COLOR}},grid:{{color:GRID_COLOR}}}}
            }}
        }}
    }});"""
            chart_block = BeautifulSoup(
                f'<div class="chart-card" style="margin-top:0.75rem;margin-bottom:1.5rem">'
                f'<div class="chart-title">{xh} / {yh} / {rh}</div>'
                f'<div class="chart-wrap" style="height:clamp(220px,26vh,320px)">'
                f'<canvas id="{chart_id}"></canvas></div></div>',
                'html.parser'
            )
            table.insert_after(chart_block)
            continue

        # ── 蝴蝶图：两组数据对称展示，左侧数据取负值 ─────────────────────────
        if chart_type == 'butterfly':
            lc, rc_idx = num_cols[0], num_cols[1]
            lvals = [_try_parse_num(r[lc]) if lc < len(r) else 0 for r in data_rows]
            rvals = [_try_parse_num(r[rc_idx]) if rc_idx < len(r) else 0 for r in data_rows]
            lvals = [-(v if v is not None else 0) for v in lvals]   # 左侧取负
            rvals = [v if v is not None else 0 for v in rvals]
            lh = headers[lc] if lc < len(headers) else '左'
            rh = headers[rc_idx] if rc_idx < len(headers) else '右'
            datasets_str = (
                f'[{{label:"{lh}",data:{json.dumps(lvals)},backgroundColor:"{chart_colors[0]}",'
                f'borderRadius:4,borderSkipped:false}},'
                f'{{label:"{rh}",data:{json.dumps(rvals)},backgroundColor:"{chart_colors[1]}",'
                f'borderRadius:4,borderSkipped:false}}]'
            )
            chart_h = f'{len(data_rows) * 36 + 60}px' if len(data_rows) > 6 else 'clamp(200px,24vh,300px)'
            charts_js += f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'bar',
        data: {{labels:{json.dumps(labels)},datasets:{datasets_str}}},
        options: {{
            responsive:true, maintainAspectRatio:false,
            indexAxis:'y',
            plugins:{{legend:{{display:true}},tooltip:{{...TOOLTIP_STYLE,callbacks:{{
                label: ctx => ` ${{ctx.dataset.label}}: ${{Math.abs(ctx.parsed.x)}}`
            }}}}}},
            scales:{{
                x:{{stacked:true,grid:{{color:GRID_COLOR}},ticks:{{callback:v=>Math.abs(v)}}}},
                y:{{stacked:true,grid:{{display:false}}}}
            }}
        }}
    }});"""
            chart_block = BeautifulSoup(
                f'<div class="chart-card" style="margin-top:0.75rem;margin-bottom:1.5rem">'
                f'<div class="chart-title">{lh} vs {rh}</div>'
                f'<div class="chart-wrap" style="height:{chart_h}">'
                f'<canvas id="{chart_id}"></canvas></div></div>',
                'html.parser'
            )
            table.insert_after(chart_block)
            continue

        # ── Chart.js 标准图表（bar/line/doughnut/radar）─────────────────────
        cjs_type_map = {
            'bar-h': 'bar', 'bar-grouped': 'bar', 'bar-stacked': 'bar',
            'doughnut': 'doughnut', 'line': 'line', 'radar': 'radar',
        }
        cjs_type = cjs_type_map.get(chart_type, 'bar')

        # ── 雷达图：转置数据方向 ──────────────────────────────────────────
        # labels = 能力维度列名（X轴/雷达轴），每行数据 = 一个 dataset
        if chart_type == 'radar':
            radar_labels = [headers[vc] if vc < len(headers) else f'列{vc+1}' for vc in num_cols]
            radar_datasets = []
            for ri, r in enumerate(data_rows):
                row_label = r[label_col] if label_col < len(r) else f'行{ri+1}'
                row_vals = [_try_parse_num(r[vc]) if vc < len(r) else 0 for vc in num_cols]
                row_vals = [v if v is not None else 0 for v in row_vals]
                c = chart_colors[ri % len(chart_colors)]
                radar_datasets.append(
                    f'{{label:{json.dumps(row_label)},data:{json.dumps(row_vals)},'
                    f'borderColor:{json.dumps(c)},backgroundColor:{json.dumps(c+"33")},'
                    f'pointRadius:4,borderWidth:2,pointHoverRadius:6}}'
                )
            datasets_str = ','.join(radar_datasets)
            radar_labels_js = json.dumps(radar_labels)
            scales_js = ''
            show_legend = 'true'
            chart_h = 'clamp(260px, 32vh, 380px)'
            charts_js += f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: 'radar',
        data: {{labels:{radar_labels_js},datasets:[{datasets_str}]}},
        options: {{
            responsive:true, maintainAspectRatio:false,
            plugins:{{legend:{{display:true}},tooltip:TOOLTIP_STYLE}},
            scales:{{r:{{grid:{{color:GRID_COLOR}},pointLabels:{{color:'rgba(255,255,255,0.7)',font:{{size:12}}}},ticks:{{display:false}}}}}}
        }}
    }});"""
            chart_title_text = headers[label_col] if label_col < len(headers) else ''
            title_tag = f'<div class="chart-title">{chart_title_text}</div>' if chart_title_text else ''
            chart_block = BeautifulSoup(
                f'<div class="chart-card" style="margin-top:0.75rem;margin-bottom:1.5rem">'
                f'{title_tag}'
                f'<div class="chart-wrap" style="height:{chart_h}">'
                f'<canvas id="{chart_id}"></canvas></div></div>',
                'html.parser'
            )
            table.insert_after(chart_block)
            continue

        datasets_parts = []
        for di, vc in enumerate(num_cols):
            col_label = headers[vc] if vc < len(headers) else f'列{vc+1}'
            vals = [_try_parse_num(r[vc]) if vc < len(r) else 0 for r in data_rows]
            vals = [v if v is not None else 0 for v in vals]
            c = chart_colors[di % len(chart_colors)]

            if chart_type == 'doughnut':
                bg = json.dumps([chart_colors[i % len(chart_colors)] for i in range(len(vals))])
                datasets_parts.append(
                    f'{{data:{json.dumps(vals)},backgroundColor:{bg},borderWidth:0,hoverOffset:8}}'
                )
            elif chart_type == 'line':
                datasets_parts.append(
                    f'{{label:{json.dumps(col_label)},data:{json.dumps(vals)},'
                    f'borderColor:{json.dumps(c)},backgroundColor:{json.dumps(c+"1a")},'
                    f'fill:{"true" if len(num_cols)==1 else "false"},tension:0.4,pointRadius:3,borderWidth:2}}'
                )
            elif chart_type == 'bar-stacked':
                total_ds = len(num_cols)
                # 顶部 segment：上两角圆角；底部 segment：下两角圆角；中间：全直角
                r = 4
                if di == 0 and total_ds == 1:
                    br = f'{{topLeft:{r},topRight:{r},bottomLeft:{r},bottomRight:{r}}}'
                elif di == 0:
                    br = f'{{topLeft:0,topRight:0,bottomLeft:{r},bottomRight:{r}}}'
                elif di == total_ds - 1:
                    br = f'{{topLeft:{r},topRight:{r},bottomLeft:0,bottomRight:0}}'
                else:
                    br = '0'
                datasets_parts.append(
                    f'{{label:{json.dumps(col_label)},data:{json.dumps(vals)},'
                    f'backgroundColor:{json.dumps(c)},borderRadius:{br},borderSkipped:false,'
                    f'barPercentage:0.6,categoryPercentage:0.7}}'
                )
            else:
                single = len(num_cols) == 1
                bg = json.dumps([chart_colors[i % len(chart_colors)] for i in range(len(vals))]) if single else json.dumps(c)
                datasets_parts.append(
                    f'{{label:{json.dumps(col_label)},data:{json.dumps(vals)},'
                    f'backgroundColor:{bg},borderRadius:5,borderSkipped:false}}'
                )

        datasets_str = ','.join(datasets_parts)

        if chart_type in ('doughnut', 'radar'):
            scales_js = ''
        elif chart_type == 'bar-h':
            scales_js = 'scales:{x:{grid:{color:GRID_COLOR}},y:{grid:{display:false}}}'
        elif chart_type == 'bar-stacked':
            scales_js = 'scales:{x:{stacked:true,grid:{display:false}},y:{stacked:true,grid:{color:GRID_COLOR}}}'
        else:
            scales_js = 'scales:{x:{grid:{display:false}},y:{grid:{color:GRID_COLOR}}}'

        index_axis = "indexAxis:'y'," if chart_type == 'bar-h' else ''
        show_legend = 'true' if (len(num_cols) > 1 or chart_type == 'doughnut') else 'false'

        if chart_type == 'bar-h' and len(data_rows) > 6:
            chart_h = f'{len(data_rows) * 36 + 50}px'
        else:
            chart_h = 'clamp(180px, 22vh, 280px)'

        charts_js += f"""
    new Chart(document.getElementById('{chart_id}'), {{
        type: '{cjs_type}',
        data: {{labels:{json.dumps(labels)},datasets:[{datasets_str}]}},
        options: {{
            responsive:true, maintainAspectRatio:false,
            {index_axis}
            plugins:{{legend:{{display:{show_legend}}},tooltip:TOOLTIP_STYLE}},
            {scales_js}
        }}
    }});"""

        if chart_type in ('bar-grouped', 'bar-stacked', 'radar', 'line', 'area-stacked'):
            chart_title_text = headers[label_col] if label_col < len(headers) else ''
        else:
            chart_title_text = headers[num_cols[0]] if num_cols[0] < len(headers) else ''
        title_tag = f'<div class="chart-title">{chart_title_text}</div>' if chart_title_text else ''
        chart_block = BeautifulSoup(
            f'<div class="chart-card" style="margin-top:0.75rem;margin-bottom:1.5rem">'
            f'{title_tag}'
            f'<div class="chart-wrap" style="height:{chart_h}">'
            f'<canvas id="{chart_id}"></canvas></div></div>',
            'html.parser'
        )
        table.insert_after(chart_block)

    return str(soup), charts_js


def md_to_styled_html(md_content: str, theme: dict, title: str, kpis: list,
                      charts_js: str, processed_html: str = None) -> str:
    """Convert markdown to styled HTML with the chosen theme"""

    # 使用已过图表插入处理的 html（图表随文流动），回退到重新转换
    if processed_html:
        html_body = processed_html
    elif markdown2:
        html_body = markdown2.markdown(
            md_content,
            extras=["tables", "fenced-code-blocks", "header-ids",
                    "strike", "task_list", "footnotes"]
        )
    else:
        html_body = md_content
        html_body = re.sub(r'^### (.+)$', r'<h3>\1</h3>', html_body, flags=re.MULTILINE)
        html_body = re.sub(r'^## (.+)$', r'<h2>\1</h2>', html_body, flags=re.MULTILINE)
        html_body = re.sub(r'^# (.+)$', r'<h1>\1</h1>', html_body, flags=re.MULTILINE)
        html_body = re.sub(r'\*\*(.+?)\*\*', r'<strong>\1</strong>', html_body)
        html_body = re.sub(r'\n\n', r'</p><p>', html_body)
        html_body = f'<p>{html_body}</p>'
    
    # Build KPI HTML
    kpi_html = ""
    if kpis:
        kpi_items = ""
        for i, kpi in enumerate(kpis):
            tab_var = f"var(--tab-{(i % 5) + 1})" if theme.get("has_tabs") else "var(--accent)"
            data_attr = ""
            if not kpi['is_percent'] and kpi['raw_value'] >= 100:
                data_attr = f'data-target="{int(kpi["raw_value"])}"'
            kpi_items += f"""
            <div class="kpi-item" style="border-left-color:{tab_var}">
                <div class="kpi-num" {data_attr}>{kpi['display']}</div>
                <div class="kpi-label">{kpi['label']}</div>
            </div>"""
        kpi_html = f'<div class="kpi-row">{kpi_items}\n        </div>'

    # Notebook Tabs specific elements
    tabs_html = ""
    binder_html = ""
    if theme.get("has_tabs"):
        binder_html = """
    <div class="binder-holes">
        <div class="hole"></div>
        <div class="hole"></div>
        <div class="hole"></div>
        <div class="hole"></div>
    </div>"""
        tabs_html = """
    <div class="tabs">
        <div class="tab active" style="background:var(--tab-1)">概述</div>
        <div class="tab" style="background:var(--tab-2)">数据</div>
        <div class="tab" style="background:var(--tab-3)">分析</div>
        <div class="tab" style="background:var(--tab-4)">结论</div>
        <div class="tab" style="background:var(--tab-5)">附录</div>
    </div>"""

    theme_type = theme.get("type", "dark")
    is_light = theme_type == "light"
    
    # Paper width - docs feel narrower and more readable
    max_width = "860px"
    
    font_link = f'<link href="{theme["font_url"]}" rel="stylesheet">' if theme.get("font_url") else ""
    font_extra = theme.get("font_extra", "")
    
    notebook_tabs_extra_css = ""
    if theme.get("has_tabs"):
        notebook_tabs_extra_css = """
/* === Notebook Tabs Specific === */
.paper {
    position: relative;
    padding-left: clamp(3rem, 7vw, 5rem);
    box-shadow: 0 20px 60px rgba(0,0,0,0.4);
    border-radius: 4px;
    overflow: visible;
}
.binder-holes {
    position: absolute;
    left: clamp(0.8rem, 2vw, 1.2rem);
    top: 0; bottom: 0;
    display: flex;
    flex-direction: column;
    justify-content: space-evenly;
    pointer-events: none;
    padding: 2rem 0;
}
.hole {
    width: clamp(16px, 2vw, 20px);
    height: clamp(16px, 2vw, 20px);
    border-radius: 50%;
    background: var(--bg-outer);
    border: 2px solid rgba(0,0,0,0.2);
}
.tabs {
    position: absolute;
    right: calc(-1 * clamp(26px, 3.2vw, 40px));
    top: clamp(1.5rem, 4vw, 2.5rem);
    display: flex;
    flex-direction: column;
    gap: 4px;
}
.tab {
    width: clamp(26px, 3.2vw, 40px);
    height: clamp(55px, 7.5vw, 75px);
    border-radius: 0 4px 4px 0;
    display: flex;
    align-items: center;
    justify-content: center;
    cursor: pointer;
    transition: transform 0.2s ease;
    writing-mode: vertical-rl;
    font-size: clamp(0.48rem, 0.9vh, 0.65rem);
    font-family: var(--font-body);
    font-weight: 600;
    color: rgba(0,0,0,0.5);
    letter-spacing: 0.05em;
    text-transform: uppercase;
    user-select: none;
}
.tab:hover, .tab.active { transform: translateX(-4px); }
"""
    
    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{title}</title>
{font_link}
{font_extra}
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>
/* === BASE === */
*, *::before, *::after {{ box-sizing: border-box; margin: 0; padding: 0; }}
html {{ font-size: clamp(13px, 1.4vw, 17px); }}
@media (prefers-reduced-motion: reduce) {{
    *, *::before, *::after {{ animation-duration: 0.01ms !important; transition-duration: 0.01ms !important; }}
}}

/* === THEME VARS === */
:root {{
    {theme["vars"]}
}}

/* === LAYOUT === */
body {{
    font-family: var(--font-body);
    background: var(--bg-outer);
    color: var(--text-primary);
    min-height: 100vh;
    padding: clamp(1rem, 3vw, 2.5rem);
}}

.paper {{
    background: var(--bg-page);
    max-width: {max_width};
    margin: 0 auto;
    padding: clamp(2rem, 5vw, 4rem);
}}

/* === HEADER === */
.doc-header {{
    margin-bottom: clamp(1.5rem, 4vw, 3rem);
    padding-bottom: 1.5rem;
    border-bottom: 2px solid var(--accent);
}}
.doc-eyebrow {{
    font-size: clamp(0.6rem, 0.85vw, 0.75rem);
    text-transform: uppercase;
    letter-spacing: 0.12em;
    color: var(--text-secondary);
    margin-bottom: 0.5rem;
}}
.doc-title {{
    font-family: var(--font-display);
    font-size: clamp(1.6rem, 3.5vw, 2.8rem);
    font-weight: 700;
    line-height: 1.15;
    color: var(--text-primary);
}}
.doc-subtitle {{
    font-size: clamp(0.8rem, 1.2vw, 1rem);
    color: var(--text-secondary);
    margin-top: 0.5rem;
}}

/* === KPI ROW === */
.kpi-row {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(140px, 1fr));
    gap: clamp(0.6rem, 1.8vw, 1rem);
    margin: clamp(1.2rem, 3vw, 2rem) 0;
}}
.kpi-item {{
    background: var(--bg-page);
    border-radius: 8px;
    padding: clamp(0.8rem, 2vw, 1.2rem);
    border-left: 4px solid var(--accent);
    {'box-shadow: 0 2px 8px rgba(0,0,0,0.06);' if is_light else 'border: 1px solid var(--border);'}
}}
.kpi-num {{
    font-family: var(--font-display);
    font-size: clamp(1.3rem, 2.8vw, 2rem);
    font-weight: 700;
    line-height: 1;
    color: var(--text-primary);
}}
.kpi-label {{
    font-size: clamp(0.6rem, 0.85vw, 0.72rem);
    color: var(--text-secondary);
    margin-top: 0.35rem;
    text-transform: uppercase;
    letter-spacing: 0.06em;
}}

/* === MARKDOWN CONTENT === */
.doc-content h1 {{
    font-family: var(--font-display);
    font-size: clamp(1.4rem, 2.5vw, 2rem);
    font-weight: 700;
    color: var(--text-primary);
    margin: clamp(1.5rem, 3vw, 2.5rem) 0 0.75rem;
    padding-bottom: 0.4rem;
    border-bottom: 2px solid var(--accent);
}}
.doc-content h2 {{
    font-family: var(--font-display);
    font-size: clamp(1.1rem, 2vw, 1.5rem);
    font-weight: 700;
    color: var(--text-primary);
    margin: clamp(1.2rem, 2.5vw, 2rem) 0 0.6rem;
    padding-left: 0.75rem;
    border-left: 3px solid var(--accent);
}}
.doc-content h3 {{
    font-family: var(--font-display);
    font-size: clamp(0.95rem, 1.5vw, 1.2rem);
    font-weight: 700;
    color: var(--text-primary);
    margin: clamp(0.8rem, 2vw, 1.4rem) 0 0.5rem;
}}
.doc-content p {{
    font-size: clamp(0.82rem, 1.2vw, 1rem);
    line-height: 1.75;
    color: var(--text-primary);
    margin-bottom: 1em;
}}
.doc-content ul, .doc-content ol {{
    padding-left: 1.5em;
    margin-bottom: 1em;
}}
.doc-content li {{
    font-size: clamp(0.82rem, 1.2vw, 1rem);
    line-height: 1.7;
    color: var(--text-primary);
    margin-bottom: 0.3em;
}}
.doc-content blockquote {{
    border-left: 4px solid var(--accent);
    padding: 0.75rem 1.25rem;
    margin: 1.5rem 0;
    background: var(--accent-light);
    font-style: italic;
    font-size: clamp(0.9rem, 1.4vw, 1.1rem);
    color: var(--text-primary);
}}
.doc-content code {{
    font-family: 'JetBrains Mono', 'Fira Code', monospace;
    font-size: 0.85em;
    background: var(--accent-light);
    padding: 0.15em 0.4em;
    border-radius: 3px;
    color: var(--accent);
}}
.doc-content pre {{
    background: {'rgba(0,0,0,0.06)' if is_light else 'rgba(255,255,255,0.04)'};
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 1rem 1.25rem;
    overflow-x: auto;
    margin: 1.25rem 0;
    font-size: clamp(0.72rem, 1vw, 0.85rem);
}}
.doc-content pre code {{
    background: none;
    padding: 0;
    color: var(--text-primary);
}}
.doc-content strong {{ font-weight: 700; }}
.doc-content em {{ font-style: italic; }}
.doc-content hr {{
    border: none;
    border-top: 1px solid var(--border);
    margin: 2rem 0;
}}

/* === TABLES === */
.doc-content table {{
    width: 100%;
    border-collapse: collapse;
    margin: 1.25rem 0;
    font-size: clamp(0.72rem, 1vw, 0.85rem);
    overflow-x: auto;
    display: block;
}}
.doc-content th {{
    background: var(--accent);
    color: {'rgba(0,0,0,0.85)' if theme.get('has_tabs') else 'white'};
    padding: 0.6rem 0.9rem;
    text-align: left;
    font-weight: 700;
    font-size: clamp(0.62rem, 0.85vw, 0.75rem);
    text-transform: uppercase;
    letter-spacing: 0.04em;
    white-space: nowrap;
}}
.doc-content td {{
    padding: 0.5rem 0.9rem;
    border-bottom: 1px solid var(--border);
    color: var(--text-primary);
}}
.doc-content tr:last-child td {{ border-bottom: none; }}
.doc-content tr:nth-child(even) td {{
    background: {'rgba(0,0,0,0.025)' if is_light else 'rgba(255,255,255,0.025)'};
}}
.doc-content tr:hover td {{
    background: var(--accent-light);
    transition: background 0.15s;
}}

/* === CHARTS === */
.chart-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(320px, 1fr));
    gap: clamp(0.8rem, 2vw, 1.5rem);
    margin: 1.5rem 0;
}}
.chart-card {{
    background: {'rgba(0,0,0,0.03)' if is_light else 'rgba(255,255,255,0.03)'};
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: clamp(0.9rem, 2vw, 1.5rem);
}}
.chart-title {{
    font-size: clamp(0.78rem, 1.1vw, 0.92rem);
    font-weight: 700;
    color: var(--text-primary);
    margin-bottom: 1rem;
}}
.chart-wrap {{
    position: relative;
    height: clamp(160px, 20vh, 260px);
}}

/* === 导出按钮 === */
.export-excel-btn {{
    display: inline-flex; align-items: center;
    background: {'rgba(0,0,0,0.06)' if is_light else 'rgba(255,255,255,0.08)'};
    border: 1px solid var(--border); color: var(--text-primary);
    border-radius: 8px; padding: 0.45rem 0.9rem;
    font-size: clamp(0.68rem, 0.9vw, 0.8rem); font-family: var(--font-body);
    cursor: pointer; transition: all 0.2s ease;
}}
.export-excel-btn:hover {{
    background: var(--accent-light);
    border-color: var(--accent);
    transform: translateY(-1px);
}}

/* === 页脚 === */
.doc-footer {{
    margin-top: 2.5rem;
    padding-top: 1rem;
    border-top: 1px solid var(--border);
    font-size: clamp(0.62rem, 0.85vw, 0.72rem);
    color: var(--text-secondary);
    display: flex;
    justify-content: space-between;
    flex-wrap: wrap;
    gap: 0.4rem;
}}

/* === RESPONSIVE === */
@media (max-width: 600px) {{
    .kpi-row {{ grid-template-columns: repeat(2, 1fr); }}
    .chart-grid {{ grid-template-columns: 1fr; }}
    .paper {{ padding: 1.5rem; }}
}}
@media (max-width: 360px) {{
    .kpi-row {{ grid-template-columns: 1fr; }}
}}

{notebook_tabs_extra_css}
</style>
</head>
<body>
<div class="paper">
    {binder_html}
    {tabs_html}

    <!-- Document Header -->
    <header class="doc-header">
        <p class="doc-eyebrow">文档报告 · {datetime.now().strftime('%Y年%m月%d日')}</p>
        <h1 class="doc-title">{title}</h1>
    </header>

    <!-- KPI Row (auto-detected) -->
    {kpi_html}

    <!-- Main Content（图表已随文插入到对应表格之后） -->
    <div class="doc-content">
        {html_body}
    </div>

    <!-- 导出按钮 -->
    <div style="margin-top:1.5rem; text-align:right">
        <button class="export-excel-btn" onclick="exportDocExcel()">
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" style="vertical-align:middle; margin-right:0.3rem">
                <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                <polyline points="7 10 12 15 17 10"/>
                <line x1="12" y1="15" x2="12" y2="3"/>
            </svg>
            导出 Excel
        </button>
    </div>

    <!-- 页脚 -->
    <footer class="doc-footer">
        <span>由 data-analysis-suite skill 生成</span>
        <span>样式：{theme.get("type","dark")} 主题（frontend-slides，MIT 协议）</span>
    </footer>
</div>

<script>
/* ── Chart.js Global Setup ── */
const IS_LIGHT = {'true' if is_light else 'false'};
const GRID_COLOR = IS_LIGHT ? 'rgba(0,0,0,0.06)' : 'rgba(255,255,255,0.06)';
const TEXT_COLOR = IS_LIGHT ? 'rgba(0,0,0,0.7)' : 'rgba(255,255,255,0.75)';

Chart.defaults.color = TEXT_COLOR;
Chart.defaults.borderColor = GRID_COLOR;
const csVars = getComputedStyle(document.documentElement);
Chart.defaults.font.family = csVars.getPropertyValue('--font-body').trim() || 'sans-serif';

const TOOLTIP_STYLE = {{
    backgroundColor: IS_LIGHT ? '#ffffff' : '#1a1a2e',
    titleColor: IS_LIGHT ? '#1a1a1a' : '#ffffff',
    bodyColor: IS_LIGHT ? 'rgba(0,0,0,0.75)' : 'rgba(255,255,255,0.8)',
    borderColor: csVars.getPropertyValue('--accent').trim(),
    borderWidth: 1, cornerRadius: 8, padding: 12,
}};

/* ── Table-derived Charts ── */
{charts_js}

/* ── KPI 数字动画（滚动触发） ── */
const kpiFmt = new Intl.NumberFormat('zh-CN');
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
            el.textContent = kpiFmt.format(Math.round(target * e));
            if (p < 1) requestAnimationFrame(animate);
        }};
        requestAnimationFrame(animate);
    }}, {{ threshold: 0.5 }});
    observer.observe(el);
}});

/* ── 导出 Excel（SheetJS 浏览器端） ── */
function exportDocExcel() {{
    const wb = XLSX.utils.book_new();
    let sheetCount = 0;

    // 导出页面中所有表格
    document.querySelectorAll('table').forEach((tbl, idx) => {{
        const ws = XLSX.utils.table_to_sheet(tbl);
        XLSX.utils.book_append_sheet(wb, ws, '表格' + (idx + 1));
        sheetCount++;
    }});

    // 导出 KPI 数据
    const kpiRows = [['指标', '数值']];
    document.querySelectorAll('.kpi-item').forEach(item => {{
        const num = item.querySelector('.kpi-num')?.textContent || '';
        const lbl = item.querySelector('.kpi-label')?.textContent || '';
        if (lbl || num) kpiRows.push([lbl, num]);
    }});
    if (kpiRows.length > 1) {{
        const wsKpi = XLSX.utils.aoa_to_sheet(kpiRows);
        XLSX.utils.book_append_sheet(wb, wsKpi, 'KPI汇总');
        sheetCount++;
    }}

    if (sheetCount === 0) {{
        alert('未找到可导出的表格数据');
        return;
    }}

    const ts = new Date().toLocaleDateString('zh-CN').replace(/\//g, '-');
    XLSX.writeFile(wb, '{title}_数据_' + ts + '.xlsx');
}}
</script>
</body>
</html>"""
    
    return html


# ─── Main──────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Docs/Markdown → 精美交互式 HTML 报告（中文界面）+ 可选导出 Excel",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
主题: notebook-tabs（默认）, electric-studio, bold-signal, dark-botanical,
     creative-voltage, paper-ink, vintage-editorial, terminal-green,
     swiss-modern, neon-cyber, pastel-geometry, split-pastel

示例:
  python3 docs_to_html.py report.md output.html
  python3 docs_to_html.py doc.md report.html --theme electric-studio --title "Q4复盘报告"
  python3 docs_to_html.py doc.docx report.html --theme paper-ink --export-excel
        """
    )
    parser.add_argument("input", help="输入文件（.md / .markdown / .txt / .docx）")
    parser.add_argument("output", help="输出 HTML 文件")
    parser.add_argument("--theme", "-t", default="notebook-tabs",
                        choices=list(THEMES.keys()),
                        help="视觉主题（默认：notebook-tabs）")
    parser.add_argument("--title", help="报告标题（默认使用文件名）")
    parser.add_argument("--export-excel", action="store_true",
                        help="同时将文档中的表格数据导出为 Excel 文件")
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"错误：文件不存在：{args.input}")
        sys.exit(1)

    print(f"📄 正在读取 {args.input}...")
    md_content = read_input(input_path)
    word_count = len(md_content.split())
    print(f"   字数/词数：{word_count:,}")

    # 提取 KPI
    print("🔍 正在提取 KPI...")
    kpis = extract_kpis(md_content)
    print(f"   发现 KPI 指标：{len(kpis)} 个")

    # 获取主题
    theme = THEMES.get(args.theme, THEMES["notebook-tabs"])

    # 转换 Markdown → HTML
    print(f"🎨 正在生成 HTML（主题：{args.theme}）...")
    if markdown2:
        html_body_raw = markdown2.markdown(
            md_content,
            extras=["tables", "fenced-code-blocks", "header-ids",
                    "strike", "task_list", "footnotes"]
        )
    else:
        html_body_raw = md_content  # 降级处理

    # 提取表格，自动生成图表（随文插入，不破坏叙事顺序）
    processed_html, charts_js = extract_tables(html_body_raw, theme["chart_colors"])
    chart_count = charts_js.count("new Chart(")
    from bs4 import BeautifulSoup as _BS
    _soup_count = _BS(processed_html, 'html.parser')
    svg_count = len(_soup_count.find_all('div', class_='chart-card'))
    total_charts = max(chart_count, svg_count)
    print(f"   从表格生成图表：{total_charts} 个（canvas:{chart_count} + SVG:{svg_count - chart_count}）")

    title = args.title or input_path.stem.replace('_', ' ').replace('-', ' ')

    html = md_to_styled_html(
        md_content, theme, title, kpis,
        charts_js, processed_html
    )

    output_path = Path(args.output)
    output_path.write_text(html, encoding='utf-8')
    size_kb = output_path.stat().st_size / 1024
    print(f"✅ HTML 已保存：{args.output}（{size_kb:.0f} KB）")
    print(f"   打开命令：open {args.output}")

    # 导出 Excel（可选）
    if args.export_excel:
        try:
            import pandas as pd
            print("📊 正在导出 Excel...")
            excel_path = output_path.with_suffix('.xlsx')
            # 从 markdown 解析表格
            if BeautifulSoup and html_body_raw:
                soup = BeautifulSoup(html_body_raw, 'html.parser')
                tables = soup.find_all('table')
                if tables:
                    with pd.ExcelWriter(str(excel_path), engine='openpyxl') as writer:
                        for i, tbl in enumerate(tables):
                            rows = tbl.find_all('tr')
                            headers = [th.get_text(strip=True) for th in rows[0].find_all(['th','td'])]
                            data = [[td.get_text(strip=True) for td in row.find_all(['th','td'])]
                                    for row in rows[1:]]
                            sheet_name = f'表格{i+1}'
                            df = pd.DataFrame(data, columns=headers if headers else None)
                            df.to_excel(writer, sheet_name=sheet_name, index=False)
                        # KPI 汇总
                        if kpis:
                            kpi_df = pd.DataFrame([
                                {'指标': k['label'], '数值': k['display'], '说明': ''}
                                for k in kpis
                            ])
                            kpi_df.to_excel(writer, sheet_name='KPI汇总', index=False)
                    print(f"✅ Excel 已保存：{excel_path}")
                else:
                    print("⚠️  文档中未发现表格，跳过 Excel 导出")
            else:
                print("⚠️  需要 beautifulsoup4 才能导出 Excel，请运行: pip install beautifulsoup4")
        except ImportError:
            print("⚠️  需要 pandas + openpyxl 才能导出 Excel，请运行: pip install pandas openpyxl")


if __name__ == "__main__":
    main()
