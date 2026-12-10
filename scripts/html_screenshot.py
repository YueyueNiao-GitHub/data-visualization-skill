#!/usr/bin/env python3
"""
HTML 分模块截图工具 — data-analysis-suite skill

功能：
  1. 对 HTML 文件按模块（Panel / Section / Card / Tab）自动截图
  2. 返回截图路径列表 + 模块元数据（标题、类型、位置）
  3. 供 push_with_screenshots.py 调用，将截图上传到 Docs 文档

截图策略（自动适配两种 HTML 结构）：
  A. 分 Tab 结构（含 .panel, .tab）：
     - 截全局 KPI 行
     - 逐 Tab 激活后截图（tab 标题 + 内容区）
  B. 普通长页面结构（含 section / h2 分节）：
     - 按 section 或 h2 滚动截图

用法：
    python3 html_screenshot.py <html_file> [--out-dir <dir>] [--width 1440]

依赖：
    pip install playwright && python3 -m playwright install chromium
"""

import argparse
import json
import sys
import time
from pathlib import Path

try:
    from playwright.sync_api import sync_playwright, Page
except ImportError:
    print("❌ 需要安装 playwright：pip install playwright && python3 -m playwright install chromium")
    sys.exit(1)


# ─── 截图配置 ────────────────────────────────────────────────────────────────

DEFAULT_WIDTH  = 1440   # 视口宽度（px）
DEFAULT_HEIGHT = 900    # 初始视口高度
SCALE          = 1.5    # deviceScaleFactor（视网膜清晰度）
WAIT_AFTER_TAB = 600    # 切换 Tab 后等待图表渲染（ms）
WAIT_AFTER_LOAD = 1200  # 页面加载后等待（ms）
IMG_FORMAT     = "png"  # 截图格式

# 截图宽度控制（按模块类型）
MODULE_MAX_W = {
    "kpi_row":   1380,   # KPI 行全宽
    "tab_full":  1380,   # Tab 完整内容
    "section":   1380,   # 普通段落
    "card":      680,    # 单个卡片（半宽）
    "chart":     680,    # 图表（半宽）
    "table":     1380,   # 表格全宽
    "full_page": 1380,   # 兜底全页
}


# ─── 主截图函数 ───────────────────────────────────────────────────────────────

def screenshot_html(html_path: Path, out_dir: Path, width: int = DEFAULT_WIDTH) -> list[dict]:
    """
    对 HTML 文件分模块截图。

    返回：
        [
          {
            "file": Path,         # 截图文件路径
            "title": str,         # 模块标题
            "type": str,          # 模块类型：kpi_row / tab / section / full_page
            "order": int,         # 顺序编号（从 0 开始）
          },
          ...
        ]
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    shots = []

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        ctx = browser.new_context(
            viewport={"width": width, "height": DEFAULT_HEIGHT},
            device_scale_factor=SCALE,
        )
        page = ctx.new_page()

        # 加载本地 HTML（file:// 协议）
        url = html_path.resolve().as_uri()
        page.goto(url, wait_until="networkidle", timeout=30_000)
        page.wait_for_timeout(WAIT_AFTER_LOAD)

        # ── 检测页面结构 ─────────────────────────────────────────────
        has_tabs   = page.locator(".tab").count() > 0
        has_panels = page.locator(".panel").count() > 0
        has_kpi    = page.locator(".kpi-row, .kpi_row").count() > 0

        if has_tabs and has_panels:
            shots = _screenshot_tabbed(page, out_dir, width, html_path.stem)
        else:
            shots = _screenshot_sectioned(page, out_dir, width, html_path.stem)

        ctx.close()
        browser.close()

    print(f"  📸 共截图 {len(shots)} 张")
    return shots


# ─── Tab 结构截图 ─────────────────────────────────────────────────────────────

def _screenshot_tabbed(page: "Page", out_dir: Path, width: int, stem: str) -> list[dict]:
    """处理含 Tab 切换的 Dashboard HTML"""
    shots = []
    order = 0

    # 1. 先截"全页头部"（标题 + KPI + Tab 导航栏）
    header_sel = ".tb, .topbar, header"
    kpi_sel    = ".kpi-row, .kpi_row"

    # 截顶部标题区域
    header_loc = page.locator(header_sel).first
    if header_loc.count() > 0:
        f = out_dir / f"{stem}_00_header.png"
        _shot_element_or_viewport(page, header_loc, f, width, padding=20)
        shots.append({"file": f, "title": "看板标题总览", "type": "header", "order": order})
        order += 1

    # 2. 逐 Tab 截图
    tabs = page.locator(".tab").all()
    print(f"    检测到 {len(tabs)} 个 Tab")

    for i, tab in enumerate(tabs):
        tab_name = (tab.inner_text() or f"Tab{i+1}").strip()

        # 激活此 Tab
        tab.click()
        page.wait_for_timeout(WAIT_AFTER_TAB)

        # 激活的 panel
        panel = page.locator(".panel.active").first
        if panel.count() == 0:
            panel = page.locator(".panel").nth(i)

        # 先截 KPI 行（如果存在）
        kpi_in_panel = panel.locator(".kpi-row, .kpi_row").first
        if kpi_in_panel.count() > 0:
            f = out_dir / f"{stem}_{order:02d}_{_safe(tab_name)}_kpi.png"
            _shot_element_or_viewport(page, kpi_in_panel, f, width, padding=16)
            shots.append({"file": f, "title": f"{tab_name} · KPI 指标", "type": "kpi_row", "order": order})
            order += 1

        # 截图表区域（grid 内每张卡片）
        cards = panel.locator(".card, .chart-card").all()
        if len(cards) > 0:
            # 如果卡片 <= 4 张，每张单独截；否则截整个 grid
            grid_loc = panel.locator(".grid, .chart-grid").first
            if len(cards) <= 4 and grid_loc.count() > 0:
                for j, card in enumerate(cards):
                    card_title_loc = card.locator(".ct, .card-title").first
                    card_title = card_title_loc.inner_text() if card_title_loc.count() > 0 else f"图表{j+1}"
                    f = out_dir / f"{stem}_{order:02d}_{_safe(tab_name)}_chart{j+1}.png"
                    _shot_element_or_viewport(page, card, f, width, padding=12)
                    shots.append({"file": f, "title": f"{tab_name} · {card_title.strip()}", "type": "card", "order": order})
                    order += 1
            else:
                # 截整个 grid
                if grid_loc.count() > 0:
                    f = out_dir / f"{stem}_{order:02d}_{_safe(tab_name)}_charts.png"
                    _shot_element_or_viewport(page, grid_loc, f, width, padding=12)
                    shots.append({"file": f, "title": f"{tab_name} · 图表", "type": "tab_full", "order": order})
                    order += 1

        # 截表格
        tables = panel.locator(".tw, table").all()
        if tables:
            tw_loc = panel.locator(".tw").first if panel.locator(".tw").count() > 0 else panel.locator("table").first
            if tw_loc.count() > 0:
                f = out_dir / f"{stem}_{order:02d}_{_safe(tab_name)}_table.png"
                _shot_element_or_viewport(page, tw_loc, f, width, padding=12)
                shots.append({"file": f, "title": f"{tab_name} · 数据明细", "type": "table", "order": order})
                order += 1

        # 截 insight 卡片（文字分析）
        ins_grid = panel.locator(".ins-grid").first
        if ins_grid.count() > 0:
            f = out_dir / f"{stem}_{order:02d}_{_safe(tab_name)}_insight.png"
            _shot_element_or_viewport(page, ins_grid, f, width, padding=12)
            shots.append({"file": f, "title": f"{tab_name} · 分析洞察", "type": "card", "order": order})
            order += 1

    return shots


# ─── 普通段落截图 ─────────────────────────────────────────────────────────────

def _screenshot_sectioned(page: "Page", out_dir: Path, width: int, stem: str) -> list[dict]:
    """处理普通长页面结构"""
    shots = []
    order = 0

    # 按 h2 节点分割
    h2_nodes = page.locator("h2").all()

    if len(h2_nodes) < 2:
        # 没有明显章节，直接全页截图（分段）
        total_h = page.evaluate("document.documentElement.scrollHeight")
        seg_h = 1200
        n_segs = max(1, (total_h + seg_h - 1) // seg_h)
        for i in range(n_segs):
            scroll_y = i * seg_h
            page.evaluate(f"window.scrollTo(0, {scroll_y})")
            page.wait_for_timeout(300)
            f = out_dir / f"{stem}_{order:02d}_section{i+1}.png"
            page.screenshot(path=str(f), full_page=False)
            shots.append({"file": f, "title": f"第 {i+1} 段", "type": "section", "order": order})
            order += 1
        return shots

    for i, h2 in enumerate(h2_nodes):
        title = (h2.inner_text() or f"第{i+1}节").strip()
        f = out_dir / f"{stem}_{order:02d}_{_safe(title)}.png"

        # 滚动到该 h2
        h2.scroll_into_view_if_needed()
        page.wait_for_timeout(400)

        # 找下一个 h2 节点，截两个 h2 之间的区域
        # 简化处理：截当前视口（h2 在顶部）
        page.evaluate(f"""
            const el = document.querySelectorAll('h2')[{i}];
            if (el) el.scrollIntoView({{behavior:'instant', block:'start'}});
        """)
        page.wait_for_timeout(400)
        page.screenshot(path=str(f), full_page=False)
        shots.append({"file": f, "title": title, "type": "section", "order": order})
        order += 1

    return shots


# ─── 辅助函数 ─────────────────────────────────────────────────────────────────

def _shot_element_or_viewport(page: "Page", locator, filepath: Path, 
                               width: int, padding: int = 16):
    """截图单个元素（如元素不可见则截视口）"""
    try:
        # 滚动到元素
        locator.scroll_into_view_if_needed()
        page.wait_for_timeout(200)

        # 获取元素边界
        box = locator.bounding_box()
        if not box:
            page.screenshot(path=str(filepath))
            return

        # 加 padding
        x = max(0, box["x"] - padding)
        y = max(0, box["y"] - padding)
        w = min(width, box["width"] + padding * 2)
        h = box["height"] + padding * 2

        page.screenshot(
            path=str(filepath),
            clip={"x": x, "y": y, "width": w, "height": h}
        )

    except Exception as e:
        # 兜底：截全视口
        print(f"      ⚠️  元素截图失败({e})，改截视口")
        page.screenshot(path=str(filepath))


def _safe(name: str) -> str:
    """生成安全的文件名片段"""
    import re
    name = re.sub(r'[^\w\u4e00-\u9fff]', '_', name)
    return name[:20].strip('_')


# ─── 生成带截图的 Markdown ────────────────────────────────────────────────────

def build_md_with_screenshots(
    original_md: str,
    shots: list[dict],
    image_urls: dict[str, str],  # {filepath_str: docs_url}
    title: str = "可视化看板"
) -> str:
    """
    将截图 URL 插入 Markdown，生成带截图的 Docs 文档。

    策略：
    - header 类型 → 插入文档最开头（标题下方）
    - kpi_row     → 插入对应 Tab 章节的起始
    - tab/card/table/insight → 插入对应章节末尾
    - 若原 MD 有对应章节则追加到章节末，否则追加到末尾
    """
    lines = original_md.split("\n")
    result_lines = list(lines)

    # 构建章节索引：{章节标题(小写): 行号}
    section_map = {}
    for i, line in enumerate(lines):
        if line.startswith("## ") or line.startswith("### "):
            section_map[line.lstrip("#").strip().lower()] = i

    # 按 order 排序
    shots_sorted = sorted(shots, key=lambda x: x["order"])

    # 构建插入列表：{插入行号: [image_md_str]}
    insertions: dict[int, list[str]] = {}

    for shot in shots_sorted:
        url = image_urls.get(str(shot["file"]))
        if not url:
            continue

        img_md = f"\n![{shot['title']}]({url})\n"

        if shot["type"] == "header":
            # 插在标题行后
            ins_line = 1
        else:
            # 尝试匹配章节
            shot_title_lower = shot["title"].split("·")[0].strip().lower()
            ins_line = None
            for sec_title, sec_line in section_map.items():
                if shot_title_lower in sec_title or sec_title in shot_title_lower:
                    # 找到该 section 末尾（下一个 ## 之前）
                    end_line = sec_line + 1
                    while end_line < len(lines) and not lines[end_line].startswith("## "):
                        end_line += 1
                    ins_line = end_line
                    break

            if ins_line is None:
                ins_line = len(lines)  # 追加到末尾

        insertions.setdefault(ins_line, []).append(img_md)

    # 反向插入（避免行号偏移）
    offset = 0
    for line_no in sorted(insertions.keys()):
        actual_line = line_no + offset
        for img_md in insertions[line_no]:
            result_lines.insert(actual_line, img_md)
            actual_line += 1
            offset += 1

    return "\n".join(result_lines)


# ─── CLI ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="HTML 分模块截图工具")
    parser.add_argument("html", help="HTML 文件路径")
    parser.add_argument("--out-dir", "-o", default=None, help="截图输出目录（默认与 HTML 同目录）")
    parser.add_argument("--width", type=int, default=DEFAULT_WIDTH, help=f"视口宽度（默认 {DEFAULT_WIDTH}）")
    parser.add_argument("--json", action="store_true", help="输出截图列表 JSON")
    args = parser.parse_args()

    html_path = Path(args.html)
    if not html_path.exists():
        print(f"❌ 文件不存在：{args.html}")
        sys.exit(1)

    out_dir = Path(args.out_dir) if args.out_dir else html_path.parent / f"{html_path.stem}_screenshots"

    print(f"🌐 正在加载 HTML：{html_path.name}")
    shots = screenshot_html(html_path, out_dir, args.width)

    if args.json:
        print(json.dumps([
            {"file": str(s["file"]), "title": s["title"], "type": s["type"], "order": s["order"]}
            for s in shots
        ], ensure_ascii=False, indent=2))
    else:
        for s in shots:
            print(f"  [{s['order']:02d}] {s['type']:10s}  {s['title']}")
            print(f"       → {s['file'].name}")


if __name__ == "__main__":
    main()
