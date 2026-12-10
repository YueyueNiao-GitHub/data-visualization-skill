#!/usr/bin/env python3
"""
HTML 截图 → 生成干净的结构化 Markdown → 上传到 Docs

策略（v2.2 重写）：
  - 不再注入原始 MD（原始 Docs 内容章节层级复杂，注入位置难以精准匹配）
  - 改为：根据截图列表，生成一份全新的、干净的可视化摘要 Markdown
  - 每个 Tab = 一个 ## 章节，截图按顺序插入对应章节
  - 使用标准 Markdown 图片语法 ![alt](url)（Docs 能正确渲染）
  - 可视化摘要 MD 之后追加原始文本内容（可选）

用法：
    python3 push_with_screenshots.py <html_file> [--title "标题"] [--append-md <md_file>]
    python3 push_with_screenshots.py <html_file> --no-screenshot  # 跳过截图

依赖：
    pip install playwright pillow
    python3 -m playwright install chromium
"""

import sys
import re
import importlib.util
from pathlib import Path
from typing import Optional, Dict, List, Tuple
from datetime import datetime

# ─── 加载 docs-shuttle push 模块 ──────────────────────────────────────────────

PUSH_SCRIPT = Path.home() / ".codeflicker/internal/skills/docs-shuttle/scripts/push.py"


def _load_push_mod():
    if not PUSH_SCRIPT.exists():
        raise RuntimeError(f"push.py 不存在: {PUSH_SCRIPT}")
    spec = importlib.util.spec_from_file_location("push_mod", str(PUSH_SCRIPT))
    mod  = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


# ─── 截图 ─────────────────────────────────────────────────────────────────────

def _do_screenshot(html_path: Path, width: int = 1440) -> List[Dict]:
    script_dir = Path(__file__).parent
    sys.path.insert(0, str(script_dir))
    try:
        from html_screenshot import screenshot_html
    except ImportError:
        raise RuntimeError("html_screenshot.py 不在同目录，无法导入")
    out_dir = html_path.parent / f"{html_path.stem}_screenshots"
    return screenshot_html(html_path, out_dir, width)


# ─── 上传截图 ─────────────────────────────────────────────────────────────────

def _upload_shots(shots: List[Dict], push_mod, cookie: str, config: Dict) -> Dict[str, str]:
    """批量上传截图，返回 {filepath_str: image_url}"""
    if not shots:
        return {}

    shared_doc_id = push_mod.get_or_create_shared_image_doc(cookie, config)
    if not shared_doc_id:
        print("  ⚠️  无法获取图片库")
        return {}

    print(f"  🖼️  上传 {len(shots)} 张截图...")
    url_map: Dict[str, str] = {}
    for i, shot in enumerate(shots, 1):
        fp = shot["file"]
        print(f"    [{i}/{len(shots)}] {fp.name}...", end="", flush=True)
        try:
            url = push_mod.upload_single_image(cookie, fp, shared_doc_id)
            if url:
                url_map[str(fp)] = url
                print(" ✅")
            else:
                print(" ⚠️  失败")
        except Exception as e:
            print(f" ❌ {e}")

    print(f"  ✅ 成功上传 {len(url_map)}/{len(shots)} 张")
    return url_map


# ─── 生成干净的结构化 Markdown ─────────────────────────────────────────────────

def _build_clean_md(
    shots: List[Dict],
    url_map: Dict[str, str],
    doc_title: str,
    original_md: str = "",
) -> str:
    """
    根据截图列表，生成一份干净的可视化摘要 Markdown。

    结构：
      # {doc_title}
      > 生成时间 ...

      ## {Tab1名称}
      ![KPI指标](url)
      ![图表1](url)
      ![图表2](url)
      ...

      ## {Tab2名称}
      ...

      ---
      ## 原文内容（可选）
      {original_md}

    图片语法：
      - 全部使用标准 Markdown 语法 ![alt](url)
      - 不使用任何 HTML 标签（Docs Markdown 不渲染 HTML）
    """
    lines = []

    # ── 文档标题 ──────────────────────────────────────────────────────────────
    lines.append(f"# {doc_title}")
    lines.append("")
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    lines.append(f"> 📊 可视化看板摘要 · 生成于 {now}")
    lines.append("")
    lines.append("---")
    lines.append("")

    # ── 按 Tab 分组截图 ────────────────────────────────────────────────────────
    # shots 结构: {"file": Path, "title": "总览 · KPI 指标", "type": "kpi_row", "order": int}
    # title 格式: "TabName · 模块描述" 或 "看板标题总览"（header）

    # 提取 Tab 名称列表（保序、去重）
    tabs_ordered: List[str] = []
    tab_shots: Dict[str, List[Dict]] = {}

    for shot in sorted(shots, key=lambda x: x["order"]):
        title = shot["title"]

        if shot["type"] == "header":
            tab_name = "__header__"
        elif " · " in title:
            tab_name = title.split(" · ")[0].strip()
        else:
            tab_name = title.strip()

        if tab_name not in tab_shots:
            tab_shots[tab_name] = []
            tabs_ordered.append(tab_name)
        tab_shots[tab_name].append(shot)

    # ── 写入每个 Tab 的章节 ───────────────────────────────────────────────────
    for tab_name in tabs_ordered:
        tab_shots_list = tab_shots[tab_name]

        if tab_name == "__header__":
            # header 直接在文档开头插入，不单独成章节
            for shot in tab_shots_list:
                url = url_map.get(str(shot["file"]))
                if url:
                    lines.append(f"![{shot['title']}]({url})")
                    lines.append("")
            continue

        # Tab 章节标题
        lines.append(f"## {tab_name}")
        lines.append("")

        for shot in tab_shots_list:
            url = url_map.get(str(shot["file"]))
            if not url:
                continue

            # 截图描述（去掉 Tab 名称前缀）
            alt = shot["title"]
            if " · " in alt:
                alt = alt.split(" · ", 1)[1].strip()

            # 标准 Markdown 图片语法（Docs 能渲染）
            lines.append(f"![{alt}]({url})")
            lines.append("")

        lines.append("---")
        lines.append("")

    # ── 追加原始文本内容（如果有） ─────────────────────────────────────────────
    if original_md and original_md.strip():
        lines.append("## 原文内容")
        lines.append("")
        # 清理原始 MD：去除 YAML front matter
        clean_original = original_md.strip()
        if clean_original.startswith("---\n"):
            end = clean_original.find("\n---\n", 4)
            if end != -1:
                clean_original = clean_original[end + 5:].strip()
        lines.append(clean_original)
        lines.append("")

    return "\n".join(lines)


# ─── 主流程 ───────────────────────────────────────────────────────────────────

def push_html_with_screenshots(
    html_path: Path,
    md_path: Optional[Path] = None,
    title: str = None,
    skip_screenshot: bool = False,
    viewport_width: int = 1440,
    append_original: bool = False,
) -> Dict:
    """
    完整流程：HTML截图 → 上传图片 → 生成干净MD → 上传Docs

    参数：
        html_path       HTML 看板文件路径
        md_path         原始 Markdown 文件路径（可选，用于追加原文）
        title           文档标题（默认使用 HTML 文件名）
        skip_screenshot 跳过截图，直接上传原始 MD
        viewport_width  截图视口宽度
        append_original 是否在看板摘要后面追加原文内容
    """
    try:
        push_mod = _load_push_mod()
    except RuntimeError as e:
        return {"success": False, "error": str(e)}

    config = push_mod.load_config()
    cookie = config.get("cookie", "")

    if not cookie:
        return {"success": False, "error": "未配置 Cookie，请先配置 docs-shuttle"}

    valid, user = push_mod.validate_auth(cookie)
    if not valid:
        return {"success": False, "error": "Cookie 已过期，请重新配置"}

    doc_title = title or html_path.stem.replace("_", " ").replace("-", " ")
    original_md = ""
    if md_path and md_path.exists() and append_original:
        original_md = md_path.read_text(encoding="utf-8")

    shots: List[Dict] = []
    url_map: Dict[str, str] = {}

    # ── Step 1: 截图 ──────────────────────────────────────────────────────────
    if not skip_screenshot and html_path.exists():
        print(f"\n📸 正在对 HTML 看板分模块截图...")
        try:
            shots = _do_screenshot(html_path, viewport_width)
            print(f"  ✅ 截图完成，共 {len(shots)} 张")
        except Exception as e:
            print(f"  ⚠️  截图失败（{e}）")

    # ── Step 2: 上传截图 ──────────────────────────────────────────────────────
    if shots:
        url_map = _upload_shots(shots, push_mod, cookie, config)

    # ── Step 3: 生成干净的结构化 MD ───────────────────────────────────────────
    if url_map:
        print(f"\n✍️  生成结构化 Markdown（{len(url_map)} 张图片）...")
        md_content = _build_clean_md(shots, url_map, doc_title, original_md)
    elif md_path and md_path.exists():
        # 降级：直接使用原始 MD
        print(f"\n⚠️  无截图，将直接上传原始 Markdown")
        md_content = md_path.read_text(encoding="utf-8")
    else:
        return {"success": False, "error": "无截图且无原始 MD 文件"}

    # ── Step 4: 写临时 MD 文件 ───────────────────────────────────────────────
    tmp_md = html_path.parent / f"{html_path.stem}_visual_summary.md"
    tmp_md.write_text(md_content, encoding="utf-8")
    print(f"  📄 临时 MD 已生成：{tmp_md.name}（{len(md_content.splitlines())} 行）")

    # ── Step 5: 上传到 Docs ───────────────────────────────────────────────────
    print(f"\n📤 上传文档到 Docs...")
    result = push_mod.push(str(tmp_md), skip_images=True)  # 截图已单独上传，skip_images=True

    # 清理临时文件
    try:
        tmp_md.unlink()
    except Exception:
        pass

    if result.get("success"):
        return {
            "success": True,
            "url": result["url"],
            "docId": result.get("docId", ""),
            "shots": len(shots),
            "uploaded_images": len(url_map),
        }
    else:
        return {"success": False, "error": result.get("error", "上传失败")}


# ─── CLI ─────────────────────────────────────────────────────────────────────

def main():
    import argparse
    parser = argparse.ArgumentParser(
        description="HTML 看板截图 → 生成结构化 Docs 文档",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python3 push_with_screenshots.py report.html
  python3 push_with_screenshots.py report.html --title "Q4报告"
  python3 push_with_screenshots.py report.html --append-md report.md  # 追加原文
  python3 push_with_screenshots.py report.html --no-screenshot --append-md report.md
        """
    )
    parser.add_argument("html", help="HTML 文件路径")
    parser.add_argument("--title", "-t", help="文档标题（默认使用 HTML 文件名）")
    parser.add_argument("--append-md", help="追加原始 Markdown 文件内容（可选）")
    parser.add_argument("--no-screenshot", action="store_true", help="跳过截图")
    parser.add_argument("--width", type=int, default=1440, help="截图视口宽度（默认 1440）")
    args = parser.parse_args()

    html_path = Path(args.html)
    if not html_path.exists():
        print(f"❌ HTML 文件不存在：{args.html}", file=sys.stderr)
        sys.exit(1)

    md_path = Path(args.append_md) if args.append_md else None

    result = push_html_with_screenshots(
        html_path=html_path,
        md_path=md_path,
        title=args.title,
        skip_screenshot=args.no_screenshot,
        viewport_width=args.width,
        append_original=(md_path is not None),
    )

    if result["success"]:
        print(f"\n✅ 文档上传成功！")
        print(f"   截图：{result.get('shots', 0)} 张（已上传 {result.get('uploaded_images', 0)} 张）")
        print(f"🔗 链接：{result['url']}")
    else:
        print(f"\n❌ 失败：{result['error']}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
