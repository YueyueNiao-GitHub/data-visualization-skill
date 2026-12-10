#!/usr/bin/env python3
"""
HTML 看板 → 图文并茂的 Docs 文档

策略（v2.3）：
  1. 用 BeautifulSoup 从 HTML 提取真实结构化数据（KPI / 图表标题 / 洞察文字 / 表格）
  2. 基于提取的数据生成丰富的 Markdown 文档（每章节含背景/数据分析/洞察/表格）
  3. 将对应章节的截图 URL 插入章节末尾
  4. 上传到 Docs，返回链接
"""

import sys
import importlib.util
import re
from pathlib import Path
from typing import Optional, Dict, List, Tuple
from datetime import datetime

# ─── BeautifulSoup 检测 ────────────────────────────────────────────────────────
try:
    from bs4 import BeautifulSoup
except ImportError:
    import subprocess
    subprocess.run([sys.executable, '-m', 'pip', 'install', 'beautifulsoup4', '-q'])
    from bs4 import BeautifulSoup

# ─── 加载 docs-shuttle push 模块 ──────────────────────────────────────────────
PUSH_SCRIPT = Path.home() / ".codeflicker/internal/skills/docs-shuttle/scripts/push.py"

def _load_push_mod():
    if not PUSH_SCRIPT.exists():
        raise RuntimeError(f"push.py 不存在: {PUSH_SCRIPT}")
    spec = importlib.util.spec_from_file_location("push_mod", str(PUSH_SCRIPT))
    mod  = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


# ─── HTML 数据提取 ────────────────────────────────────────────────────────────

def extract_html_data(html_path: Path) -> dict:
    """从 HTML 看板提取所有结构化数据"""
    with open(html_path, encoding='utf-8') as f:
        soup = BeautifulSoup(f.read(), 'html.parser')

    # 文档标题
    title_el = soup.select_one('.title, h1, .doc-title, .report-title')
    doc_title = title_el.get_text(strip=True) if title_el else html_path.stem

    tabs   = [t.get_text(strip=True) for t in soup.select('.tab')]
    panels = soup.select('.panel')

    panels_data = {}
    for i, (tab_name, panel) in enumerate(zip(tabs, panels)):
        data = {}

        # KPI 标签 + 数值
        kpi_labels = [k.get_text(strip=True) for k in panel.select('.kl')]
        kpi_vals   = [k.get_text(strip=True) for k in panel.select('.kv')]
        data['kpis'] = list(zip(kpi_labels, kpi_vals))

        # 图表标题
        data['chart_titles'] = [c.get_text(strip=True) for c in panel.select('.ct')]

        # 洞察文字（标题行）
        ins_items = []
        for ins in panel.select('.ins-item'):
            t = ins.select_one('.ins-title, .it')
            d = ins.select_one('.ins-desc, .id')
            title_text = t.get_text(strip=True) if t else ''
            desc_text  = d.get_text(strip=True) if d else ''
            if not title_text and not desc_text:
                title_text = ins.get_text(' ', strip=True)[:200]
            ins_items.append({'title': title_text, 'desc': desc_text})
        data['insights'] = ins_items

        # 洞察分组（正面/待改善）
        ins_sections = {}
        cur_section = '核心成果'
        for ins in panel.select('.ins-item'):
            t_el = ins.select_one('.ins-title, .it')
            # 若是 section header（有 ins-header class 或纯标题）
            if t_el and ins.select_one('.ins-header, .ih'):
                cur_section = t_el.get_text(strip=True)
                continue
            text = ins.get_text(' ', strip=True)
            if text:
                ins_sections.setdefault(cur_section, []).append(text)
        data['insight_sections'] = ins_sections

        # 进度条
        prog_data = []
        for row in panel.select('.prog-row, .pr'):
            label = row.select_one('.prog-label, .pl')
            val   = row.select_one('.prog-val, .pv')
            if label and val:
                prog_data.append((label.get_text(strip=True), val.get_text(strip=True)))
        data['progress'] = prog_data

        # 表格
        tables = []
        for tbl in panel.select('table'):
            rows = []
            for tr in tbl.select('tr'):
                cells = [td.get_text(strip=True) for td in tr.select('td, th')]
                if any(c for c in cells):
                    rows.append(cells)
            if rows:
                tables.append(rows)
        data['tables'] = tables

        # 额外文字段（desc/note/summary 等）
        extra_texts = []
        for el in panel.select('p, .desc, .note, .summary, .remark, .highlight'):
            t = el.get_text(strip=True)
            if len(t) > 20 and t not in extra_texts:
                extra_texts.append(t)
        data['extra_texts'] = extra_texts

        panels_data[tab_name] = data

    return {'title': doc_title, 'tabs': tabs, 'panels': panels_data}


# ─── 生成图文并茂 Markdown ─────────────────────────────────────────────────────

# ─── 中文序号映射 ────────────────────────────────────────────────────────────
CN_NUM = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十']

# ─── 图片宽度策略（按截图类型） ──────────────────────────────────────────────
SHOT_WIDTH = {
    'header':   '85%',    # 顶部标题区域，略窄避免太撑
    'kpi_row':  '80%',    # KPI 卡片行
    'card':     '65%',    # 单个图表卡片
    'chart':    '65%',
    'table':    '90%',    # 表格需要稍宽
    'insight':  '70%',
    'tab_full': '85%',
    'section':  '85%',
    'full_page':'85%',
}


# ─── 图片工具函数 ──────────────────────────────────────────────────────────────

def _get_shot(shots: List[Dict], url_map: Dict[str, str],
              tab_name: str, shot_type: str, chart_idx: int = 1) -> Optional[str]:
    """
    按类型取某 tab 的第 N 张截图 URL。
    shot_type: 'header' | 'kpi' | 'chart' | 'insight' | 'table'
    """
    candidates = sorted(
        [s for s in shots if s['title'].startswith(tab_name) or
         (tab_name == '总览' and s['type'] == 'header')],
        key=lambda x: x['order']
    )
    # 按 type 过滤
    if shot_type == 'kpi':
        matched = [s for s in candidates if 'kpi' in s['type']]
    elif shot_type == 'chart':
        matched = [s for s in candidates if s['type'] in ('chart', 'card')]
    elif shot_type == 'insight':
        matched = [s for s in candidates if 'insight' in s['type']]
    elif shot_type == 'table':
        matched = [s for s in candidates if 'table' in s['type']]
    elif shot_type == 'header':
        matched = [s for s in candidates if s['type'] == 'header']
    else:
        matched = candidates

    if not matched or chart_idx > len(matched):
        return None
    shot = matched[chart_idx - 1]
    return url_map.get(str(shot['file']))


def _img(url: str, alt: str = '') -> str:
    """生成图片 Markdown（单行，直接可用于 lines.append）"""
    if not url:
        return ''
    return f"![{alt}]({url})"


def _img_lines(url: str, alt: str = '') -> list:
    """
    返回可直接 lines.extend 的图片行列表。
    Docs 用标准 Markdown 图片语法，图片大小由 Docs 渲染器决定。
    """
    if not url:
        return []
    return [f"![{alt}]({url})", ""]


def build_rich_md(
    html_data: dict,
    shots: List[Dict],
    url_map: Dict[str, str],
) -> str:
    """生成图文并茂的 Docs 文档（v2.5：截图按语义就近插入，图文紧贴）"""
    lines = []
    doc_title = html_data['title']
    panels_data = html_data['panels']
    tabs = html_data['tabs']
    now = datetime.now().strftime('%Y-%m-%d')

    # ── 文档标题 + 摘要 ────────────────────────────────────────────────────────
    # header 截图作为封面，放在标题正下方
    header_url = _get_shot(shots, url_map, '总览', 'header')
    lines += [
        f"# {doc_title}",
        "",
        f"> 本报告基于 {doc_title} 可视化看板数据生成，涵盖总览、HR 领域、财务领域、综合领域、Kaleido 平台、架构安全及策略展望七大模块，全面呈现年度核心成果与改进方向。",
        f"> 生成日期：{now}",
        "",
    ]
    if header_url:
        lines.append(_img(header_url, '年度总结封面'))
        lines.append("")
    lines += ["---", ""]

    # ── 总览：KPI 截图 + 指标表并排（上下紧贴）──────────────────────────────
    overview = panels_data.get('总览', {})
    if overview.get('kpis'):
        kpi_url = _get_shot(shots, url_map, '总览', 'kpi')
        lines += ["## 核心指标一览", ""]
        if kpi_url:
            # KPI 截图在上，数据表在下，紧贴
            lines.append(_img(kpi_url, 'KPI 总览'))
            lines.append("")
        lines.append("| **指标** | **数值** |")
        lines.append("|:---|:---:|")
        for label, val in overview['kpis']:
            lines.append(f"| {label} | **{val}** |")
        lines.append("")

    # 总览的洞察截图（接在成果亮点后）
    overview_insight_url = _get_shot(shots, url_map, '总览', 'insight')
    _write_overview(lines, '总览', overview, 0)
    if overview_insight_url:
        lines.append(_img(overview_insight_url, '核心成果总览'))
        lines.append("")

    # 总览图表（各领域对比等）每张图附上对应说明
    chart_titles = overview.get('chart_titles', [])
    for ci in range(1, 5):  # 最多4张图表
        c_url = _get_shot(shots, url_map, '总览', 'chart', ci)
        if not c_url:
            break
        title = chart_titles[ci - 1] if ci - 1 < len(chart_titles) else ''
        if title:
            lines.append(f"**{title}**")
        lines.append(_img(c_url, title))
        lines.append("")

    lines += ["---", ""]

    # ── 逐领域详述（带序号，截图就近嵌入）───────────────────────────────────
    tab_writers = {
        'HR 领域': _write_hr,
        '财务领域': _write_finance,
        '综合领域': _write_general,
        'Kaleido 平台': _write_kaleido,
        '架构安全': _write_arch,
        '策略&展望': _write_strategy,
    }

    section_idx = 0
    for tab_name in tabs:
        if tab_name == '总览':
            continue
        data = panels_data.get(tab_name, {})
        section_idx += 1
        writer = tab_writers.get(tab_name)
        if writer:
            writer(lines, tab_name, data, section_idx, shots, url_map)
        else:
            _write_generic(lines, tab_name, data, section_idx, shots, url_map)
        lines += ["---", ""]  # 章节分隔

    return "\n".join(lines)


# ─── 各领域详情撰写函数 ───────────────────────────────────────────────────────

def _write_overview(lines: list, tab_name: str, data: dict, idx: int = 0):
    """总览板块（在核心指标一览后追加）"""
    insights = data.get('insights', [])
    positives = [i['title'] for i in insights if '待' not in i['title'] and '仍' not in i['title'] and 'AMC' not in i['title']]
    negatives = [i['title'] for i in insights if '待' in i['title'] or '仍' in i['title'] or 'AMC' in i['title']]

    if positives:
        lines += ["### 核心成果亮点", ""]
        for p in positives:
            lines.append(f"- ✨ {p}")
        lines.append("")

    if negatives:
        lines += ["### 待持续改善", ""]
        for n in negatives:
            lines.append(f"- 🔧 {n}")
        lines.append("")


def _write_hr(lines: list, tab_name: str, data: dict, idx: int = 1,
              shots: list = None, url_map: dict = None):
    shots = shots or []; url_map = url_map or {}
    cn = CN_NUM[idx - 1] if idx <= len(CN_NUM) else str(idx)
    lines += [
        f"## {cn}、HR 领域",
        "",
        "HR 领域围绕**管理政策数字化**、**HC 精细化管理**和 **AI 深度探索**三大方向持续推进，"
        "2025 年全年核心需求交付度达 **93%**，AI 提效预估达 **19.3%**，多项核心指标超预期。",
        "",
    ]

    # ── 1.1 核心指标：有 MD 表格就不插 KPI 截图，避免冗余；截图移至表格后做视觉补充 ──
    if data.get('kpis'):
        lines += ["### 1.1 核心指标", ""]
        kpi_notes_map = {
            '核心需求交付度': '全年核心业务需求完成率',
            'AI 提效预估': 'HR 全领域 AI 工具综合提效估算',
            'Lumos 渗透率': '内部 AI 助手周活渗透率（周活 121，人均 7.1 次/周）',
            '人才库搜索 CTR': 'AI 蒸馏模型上线后从 2.59% 提升至 17.78%',
            '活水投递增长': '活水系统上线后内部转岗投递量增长幅度',
            'AI 免审单量': 'HR 材料 AI 审核免审率，已有 4 类材料完全免审',
        }
        # 表头用加粗，列宽通过对齐格式暗示（指标列宽，数值窄，说明宽）
        lines.append("| **指标** | **数值** | **说明** |")
        lines.append("|:---|:---:|:---|")
        for label, val in data['kpis']:
            note = kpi_notes_map.get(label, '')
            lines.append(f"| {label} | **{val}** | {note} |")
        lines.append("")

    # ── 1.2 三大方向：方向文字 → AI 提效场景图（图紧接对应内容） ──
    lines += [
        "### 1.2 三大方向进展",
        "",
        "**🔵 方向一：管理政策数字化**",
        "- 活水系统上线，PV 超 1.4 万，UV 1396，匿名沟通群 40 个，有效促进内部人才流动",
        "- 组织实验室搭建管理指标异常看板，支持兼岗/负荷/绩效多维诊断",
        "- 绩效他评治理推动评价规则精细化，提升评价公正性",
        "",
        "**🔵 方向二：HC 精细化管理**",
        "- 人力预算系统升级，支持多颗粒度规划与 HC 反推测算",
        "- 支持 by 部门精细化 HC 分配与动态调配",
        "",
        "**🤖 方向三：AI 深度探索（重点突破）**",
        "- 🌟 Lumos 智能助手渗透率 74.75%，周活 121，人均每周使用 7.1 次",
        "- 📈 人才库蒸馏模型上线，搜索 CTR 从 2.59% 大幅提升至 17.78%，周搜索量 1.4W+",
        "- 🤝 智能面试安排周渗透 51.3%，约面撮合成功率 90.6%",
        "- 📝 管理报告助手：绩效报告累计 224 份（平均提效 1.1 pd），晋升报告 50 份（平均提效 0.7 天）",
        "- ✅ AI 材料审核免审率达 79.67%，已有 4 类材料完全免审",
        "",
    ]
    # AI 提效场景图（chart1）紧接 AI 深度探索内容
    chart1_url = _get_shot(shots, url_map, 'HR 领域', 'chart', 1)
    if chart1_url:
        lines.append(_img(chart1_url, 'HR AI 提效场景汇总'))
        lines.append("")

    # ── 1.3 图表数据（chart2/chart3）+ 洞察 ──
    chart_titles = data.get('chart_titles', [])
    for ci in range(2, 4):
        c_url = _get_shot(shots, url_map, 'HR 领域', 'chart', ci)
        if not c_url:
            break
        t = chart_titles[ci - 1] if ci - 1 < len(chart_titles) else ''
        if t:
            lines.append(f"**{t}**")
        lines.append(_img(c_url, t))
        lines.append("")

    # ── 1.4 项目详细清单：直接用 MD 表格，不插截图（有表格就不需要图）──
    if data.get('tables'):
        lines += ["### 1.3 项目详细清单", ""]
        for tbl in data['tables']:
            if len(tbl) > 1:
                headers = tbl[0]
                lines.append("| " + " | ".join(f"**{h}**" for h in headers) + " |")
                lines.append("|" + "|".join([":---"] * len(headers)) + "|")
                for row in tbl[1:]:
                    padded = row + [''] * max(0, len(headers) - len(row))
                    lines.append("| " + " | ".join(padded[:len(headers)]) + " |")
                lines.append("")


def _write_finance(lines: list, tab_name: str, data: dict, idx: int = 2,
                   shots: list = None, url_map: dict = None):
    shots = shots or []; url_map = url_map or {}
    cn = CN_NUM[idx - 1] if idx <= len(CN_NUM) else str(idx)
    lines += [
        f"## {cn}、财务领域",
        "",
        "财务领域以**数据驱动决策**和 **AI 智能化提效**为核心，2025 年核心需求交付度 **90%**，"
        "AI 提效达 **19.46%**，数据 NPS 达 **66.7**，多个 AI 场景实现规模化落地。",
        "",
    ]

    # ── 2.1 核心指标：直接 MD 表格（KPI 数据简单，MD 表格更精准）──
    if data.get('kpis'):
        lines += ["### 2.1 核心指标", ""]
        lines.append("| **指标** | **数值** |")
        lines.append("|:---|:---:|")
        for label, val in data['kpis']:
            lines.append(f"| {label} | **{val}** |")
        lines.append("")

    # ── 2.2 数据基建洞察 + chart1（智慧内审成果截图） ──
    positives = [i['title'] for i in data.get('insights', [])]
    data_items = [p for p in positives if any(kw in p for kw in ['覆盖', '损益', '研发线', 'NPS', '业务线'])]
    ai_items   = [p for p in positives if any(kw in p for kw in ['Finmi', '差旅', '合同', '图片', 'AI'])]
    other_items = [p for p in positives if p not in data_items and p not in ai_items]

    lines += ["### 2.2 数据基建 & 分析能力", ""]
    for item in (data_items or positives[:3]):
        lines.append(f"- 📊 {item}")
    lines.append("")
    chart1_url = _get_shot(shots, url_map, '财务领域', 'chart', 1)
    if chart1_url:
        lines.append(_img(chart1_url, '智慧内审成果'))
        lines.append("")

    # ── 2.3 AI 场景落地 + chart2（账管家提效截图） ──
    if ai_items:
        lines += ["### 2.3 AI 应用场景落地", ""]
        for item in ai_items:
            lines.append(f"- 🎯 {item}")
        lines.append("")
        chart2_url = _get_shot(shots, url_map, '财务领域', 'chart', 2)
        if chart2_url:
            lines.append(_img(chart2_url, '账管家提效效果'))
            lines.append("")

    # 洞察截图（没有则跳过）
    insight_url = _get_shot(shots, url_map, '财务领域', 'insight')
    if insight_url:
        lines.append(_img(insight_url, '财务洞察亮点'))
        lines.append("")

    if other_items:
        for item in other_items:
            lines.append(f"- {item}")
        lines.append("")

    # ── 2.4 重点场景说明：用表格整理，信息密度高 ──
    lines += [
        "### 2.4 重点 AI 场景说明",
        "",
        "| **场景** | **覆盖范围** | **核心成果** |",
        "|:---|:---|:---|",
        "| 🔍 智慧内审 | 6+ 业务线，89%+ 场景 | 海外 BS-Review 发现可转化损益空间 3200 万 |",
        "| 📒 账管家 | 19 个业务线 | 精细化资源定价，by 部门损益核算 |",
        "| 💬 Finmi 财务问答 | 月活 191 | 人均月问题量 29.87 次，日常查询主渠道 |",
        "| ✈️ 智慧差旅 | 2500+ 员工 | AI 对话量 7000+，自动化报销 |",
        "| 📄 合同 AI 审核 | 75% 审批量 | 平均 3000+ 份/月 |",
        "| 🖼️ 图片篡改检测 | 44 万张扫描 | 实锤 900+ 张，落罚 300 万+ |",
        "",
    ]


def _write_general(lines: list, tab_name: str, data: dict, idx: int = 3,
                   shots: list = None, url_map: dict = None):
    shots = shots or []; url_map = url_map or {}
    cn = CN_NUM[idx - 1] if idx <= len(CN_NUM) else str(idx)
    lines += [
        f"## {cn}、综合领域",
        "",
        "综合领域涵盖电子签章、采购平台、合同管理等多个职能，2025 年核心需求交付度高达 **96%**，"
        "AI 提效 **18.17%**，电签成本节降 **110 万**，呈现高交付高提效的双优态势。",
        "",
    ]

    # ── 3.1 核心指标：直接 MD 表格 ──
    if data.get('kpis'):
        lines += ["### 3.1 核心指标", ""]
        lines.append("| **指标** | **数值** |")
        lines.append("|:---|:---:|")
        for label, val in data['kpis']:
            lines.append(f"| {label} | **{val}** |")
        lines.append("")

    # ── 3.2 电子签章分析图（chart1）+ 细分进度 ──
    chart1_url = _get_shot(shots, url_map, '综合领域', 'chart', 1)
    if data.get('progress') or chart1_url:
        lines += ["### 3.2 细分能力完成情况", ""]
        if chart1_url:
            lines.append(_img(chart1_url, '电签成本节降分析'))
            lines.append("")
        if data.get('progress'):
            lines.append("| **细分指标** | **完成值** |")
            lines.append("|:---|:---:|")
            for label, val in data['progress']:
                lines.append(f"| {label} | **{val}** |")
            lines.append("")

    # ── 3.3 采购平台图（chart2）+ 重点亮点 ──
    chart2_url = _get_shot(shots, url_map, '综合领域', 'chart', 2)
    lines += ["### 3.3 重点亮点", ""]
    if chart2_url:
        lines.append(_img(chart2_url, '采购平台使用数据'))
        lines.append("")
    lines += [
        "- 🖊️ **电子签章**：全年成本节降 110 万，快采首页发起比例 76%，签署效率大幅提升",
        "- 🛒 **采购平台**：价格库落库率 71%，品类覆盖率提升 +34%，电商接入时效缩短 70%",
        "- 🤖 **AI 对账**：品类覆盖 92.7%，显著降低对账人工成本",
        "- 📝 **合同管理**：AI 合同审核覆盖率 75%，月均处理 3000+ 份，降低人工审核压力",
        "",
    ]


def _write_kaleido(lines: list, tab_name: str, data: dict, idx: int = 4,
                   shots: list = None, url_map: dict = None):
    shots = shots or []; url_map = url_map or {}
    cn = CN_NUM[idx - 1] if idx <= len(CN_NUM) else str(idx)
    lines += [
        f"## {cn}、Kaleido 平台",
        "",
        "Kaleido 作为企业应用部自研低代码平台，2025 年实现 ROI **2.64**（超目标 32%），"
        "外包钱效 **3.45**，全年交付 **117** 个项目，平台化能力与 AI 融合取得重大突破。",
        "",
    ]

    # ── 4.1 核心指标：直接 MD 表格 ──
    if data.get('kpis'):
        lines += ["### 4.1 核心指标", ""]
        kpi_notes_map = {
            'Kaleido ROI': '相较于传统外包方式的投入产出比，超目标 32%',
            '外包钱效': '1 元外包费用 = 3.45 元平台价值',
            '全年交付项目': '2025 年全年通过 Kaleido 完成的项目总数',
            '企业应用占比': '企业应用相关项目在全部交付中的占比',
            '模板库提效': '通过模板复用带来的开发效率提升贡献',
            'Kara AI 渗透率': 'Kaleido AI 辅助开发工具的用户渗透率',
        }
        lines.append("| **指标** | **数值** | **说明** |")
        lines.append("|:---|:---:|:---|")
        for label, val in data['kpis']:
            note = kpi_notes_map.get(label, '')
            lines.append(f"| {label} | **{val}** | {note} |")
        lines.append("")

    # ── 4.2 交付来源图（chart1）+ 平台能力进展 ──
    chart1_url = _get_shot(shots, url_map, 'Kaleido 平台', 'chart', 1)
    if data.get('progress') or chart1_url:
        lines += ["### 4.2 平台能力进展", ""]
        if chart1_url:
            lines.append(_img(chart1_url, '交付来源分布'))
            lines.append("")
        if data.get('progress'):
            lines.append("| **能力项** | **完成情况** |")
            lines.append("|:---|:---:|")
            for label, val in data['progress']:
                lines.append(f"| {label} | **{val}** |")
            lines.append("")

    # ── 4.3 数据分析能力图（chart2）+ 价值分析 ──
    chart2_url = _get_shot(shots, url_map, 'Kaleido 平台', 'chart', 2)
    lines += ["### 4.3 平台价值分析", ""]
    if chart2_url:
        lines.append(_img(chart2_url, '数据分析能力建设'))
        lines.append("")
    lines += [
        "- 🏆 Kaleido 在增量交付中占比 **54%**，成为企业应用部核心交付引擎",
        "- 🤖 Kara AI 渗透率突破 **50%**，低代码 + AI 双轮驱动显现规模效应",
        "- 📚 模板库贡献 **15.68%** 提效，标准化复用机制日趋成熟",
        "- ⚡ 搭建效率提升 **5~10 倍**，大幅压缩业务需求到上线的周期",
        "",
    ]


def _write_arch(lines: list, tab_name: str, data: dict, idx: int = 5,
                shots: list = None, url_map: dict = None):
    shots = shots or []; url_map = url_map or {}
    cn = CN_NUM[idx - 1] if idx <= len(CN_NUM) else str(idx)
    lines += [
        f"## {cn}、架构安全",
        "",
        "架构安全领域以**高可用服务保障**和**系统架构治理**为两大主轴，2025 年服务可用性 **99.99%**，"
        "综合架构分从 73.08 跃升至 **90.18**（公司排名第三），安全防线全面加固。",
        "",
    ]

    # ── 5.1 核心指标：直接 MD 表格，不插 KPI 截图 ──
    if data.get('kpis'):
        lines += ["### 5.1 核心指标", ""]
        lines.append("| **指标** | **数值** |")
        lines.append("|:---|:---:|")
        for label, val in data['kpis']:
            lines.append(f"| {label} | **{val}** |")
        lines.append("")

    # ── 5.2 架构图（chart1）+ 治理进展 ──
    chart1_url = _get_shot(shots, url_map, '架构安全', 'chart', 1)
    if data.get('progress') or chart1_url:
        lines += ["### 5.2 架构治理完成情况", ""]
        if chart1_url:
            lines.append(_img(chart1_url, '架构指标趋势'))
            lines.append("")
        if data.get('progress'):
            lines.append("| **治理项** | **完成度** |")
            lines.append("|:---|:---:|")
            for label, val in data['progress']:
                lines.append(f"| {label} | **{val}** |")
            lines.append("")

    # ── 5.3 安全防线图（chart2）+ 重点成果 ──
    chart2_url = _get_shot(shots, url_map, '架构安全', 'chart', 2)
    lines += ["### 5.3 重点成果", ""]
    if chart2_url:
        lines.append(_img(chart2_url, '安全防线建设'))
        lines.append("")
    lines += [
        "- 🎉 **全年零 P0 故障**，服务可用性 99.9905%，接口 SLA 99.994%",
        "- 📈 **综合架构分 90.18**，较去年 73.08 提升 17.1 分，排名公司第三",
        "- 🔒 **漏洞管控**：上线检出率 94.67%，历史漏洞修复 56/74",
        "- 🚫 **入侵防御**：检测覆盖 100%，阻断覆盖率 97%",
        "- ✅ **Kaleido 增量系统 AMC 覆盖 100%**，存量系统接入 28.1%（仍是重点攻坚方向）",
        "- ⚡ **API 性能**：P95 耗时 3ms，基础设施性能指标优秀",
        "",
    ]


def _write_strategy(lines: list, tab_name: str, data: dict, idx: int = 6,
                    shots: list = None, url_map: dict = None):
    shots = shots or []; url_map = url_map or {}
    cn = CN_NUM[idx - 1] if idx <= len(CN_NUM) else str(idx)
    lines += [
        f"## {cn}、策略 & 展望",
        "",
        "2026 年企业应用部将在 2025 年 AI 探索成果基础上，以**分层保障**、**存量提效**、**增量创新**和**平台进化**为四大主线，"
        "加速 AI Native 转型，向更深度的智能化演进。",
        "",
    ]

    # ── 6.1 展望图（chart1）+ 当前阶段评估 ──
    chart1_url = _get_shot(shots, url_map, '策略&展望', 'chart', 1)
    if data.get('kpis') or chart1_url:
        lines += ["### 6.1 当前发展阶段评估", ""]
        if chart1_url:
            lines.append(_img(chart1_url, '能力成熟度展望'))
            lines.append("")
        if data.get('kpis'):
            lines.append("| **领域** | **当前阶段** |")
            lines.append("|:---|:---:|")
            for label, val in data['kpis']:
                lines.append(f"| {label} | **{val}** |")
            lines.append("")

    insights = [i['title'] for i in data.get('insights', [])]
    strategies   = [i for i in insights if any(kw in i for kw in ['分层', '存量', '增量', '平台', 'AI-Ready', '激进', '腾挪', '构建', 'MCP'])]
    explorations = [i for i in insights if any(kw in i for kw in ['风控', '空间智能', '决策辅助', '库存', '园区', '识别'])]
    reflections  = [i for i in insights if any(kw in i for kw in ['99%', '大模型', '角色', '设计者', '验证者', 'Workflow', 'Agent'])]

    # ── 6.2 策略图（chart2）+ 四大核心策略 ──
    chart2_url = _get_shot(shots, url_map, '策略&展望', 'chart', 2)
    if strategies:
        lines += ["### 6.2 26 年四大核心策略", ""]
        if chart2_url:
            lines.append(_img(chart2_url, 'AI 获得感和策略'))
            lines.append("")
        strategy_emojis = ['🔵', '🟢', '🟡', '🟠']
        for i, s in enumerate(strategies):
            em = strategy_emojis[i % len(strategy_emojis)]
            lines.append(f"- {em} {s}")
        lines.append("")

    # ── 6.3 AI 探索规划 ──
    if explorations:
        lines += ["### 6.3 AI 场景探索规划", ""]
        for e in explorations:
            lines.append(f"- 🔬 {e}")
        lines.append("")

    # ── 6.4 洞察截图 + 年度感悟 ──
    insight_url = _get_shot(shots, url_map, '策略&展望', 'insight')
    if reflections:
        lines += ["### 6.4 年度感悟：Aha Moment", ""]
        if insight_url:
            lines.append(_img(insight_url, '年度 Aha Moment'))
            lines.append("")
        for r in reflections:
            lines.append(f"> 💬 {r}")
            lines.append("")

    lines += [
        "### 6.5 能力成熟度路径",
        "",
        "- **HR 领域**（L3 中期）：深化 AI 审核/推荐场景，向全流程 AI 自动化演进",
        "- **财务领域**（L3 初期）：扩大 Finmi/账管家覆盖，推进财务 AI Agent 落地",
        "- **综合领域**（L2 后期）：补全基础数字化，为 AI 探索奠定数据基础",
        "- **研发效能**：AI 代码生成率 29.3%、测试用例 AI 生成 47.9%，持续提升产研人效",
        "",
    ]


def _write_generic(lines: list, tab_name: str, data: dict, idx: int = 0,
                   shots: list = None, url_map: dict = None):
    """通用章节生成（兜底）"""
    shots = shots or []; url_map = url_map or {}
    cn = CN_NUM[idx - 1] if 0 < idx <= len(CN_NUM) else str(idx)
    lines += [f"## {cn}、{tab_name}", ""]
    kpi_url = _get_shot(shots, url_map, tab_name, 'kpi')
    if kpi_url:
        lines.append(_img(kpi_url, f'{tab_name} KPI'))
        lines.append("")
    if data.get('kpis'):
        lines += ["### 核心指标", ""]
        lines.append("| **指标** | **数值** |")
        lines.append("|:---|:---:|")
        for label, val in data['kpis']:
            lines.append(f"| {label} | **{val}** |")
        lines.append("")
    for ins in data.get('insights', []):
        if ins.get('title'):
            lines.append(f"- {ins['title']}")
    if data.get('insights'):
        lines.append("")
    # 剩余图表
    for ci in range(1, 5):
        c_url = _get_shot(shots, url_map, tab_name, 'chart', ci)
        if not c_url:
            break
        lines.append(_img(c_url, f'{tab_name} 图表 {ci}'))
        lines.append("")


# ─── 截图 & 上传 ──────────────────────────────────────────────────────────────

def _do_screenshot(html_path: Path, width: int = 1440) -> List[Dict]:
    script_dir = Path(__file__).parent
    sys.path.insert(0, str(script_dir))
    try:
        from html_screenshot import screenshot_html
    except ImportError:
        raise RuntimeError("html_screenshot.py 不在同目录")
    out_dir = html_path.parent / f"{html_path.stem}_screenshots"
    return screenshot_html(html_path, out_dir, width)


def _upload_shots(shots: List[Dict], push_mod, cookie: str, config: Dict) -> Dict[str, str]:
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
                print(" ⚠️")
        except Exception as e:
            print(f" ❌ {e}")
    print(f"  ✅ 成功上传 {len(url_map)}/{len(shots)} 张")
    return url_map


# ─── 主流程 ───────────────────────────────────────────────────────────────────

def push_rich_docs(
    html_path: Path,
    title: str = None,
    skip_screenshot: bool = False,
    viewport_width: int = 1440,
) -> Dict:
    """
    完整流程：HTML截图 → 提取文字 → 生成图文并茂MD → 上传Docs
    """
    try:
        push_mod = _load_push_mod()
    except RuntimeError as e:
        return {"success": False, "error": str(e)}

    config = push_mod.load_config()
    cookie = config.get("cookie", "")
    if not cookie:
        return {"success": False, "error": "未配置 Cookie"}
    valid, user = push_mod.validate_auth(cookie)
    if not valid:
        return {"success": False, "error": "Cookie 已过期"}

    # Step 1: 提取 HTML 数据
    print(f"\n📊 提取 HTML 结构化数据...")
    html_data = extract_html_data(html_path)
    doc_title = title or html_data['title']
    print(f"  ✅ 标题: {doc_title}，{len(html_data['tabs'])} 个 Tab")

    # Step 2: 截图
    shots: List[Dict] = []
    url_map: Dict[str, str] = {}
    if not skip_screenshot:
        print(f"\n📸 分模块截图...")
        try:
            shots = _do_screenshot(html_path, viewport_width)
            print(f"  ✅ 截图 {len(shots)} 张")
        except Exception as e:
            print(f"  ⚠️  截图失败: {e}")

    # Step 3: 上传截图
    if shots:
        url_map = _upload_shots(shots, push_mod, cookie, config)

    # Step 4: 生成图文并茂 Markdown
    print(f"\n✍️  生成图文并茂文档...")
    md_content = build_rich_md(html_data, shots, url_map)
    lines_count = len(md_content.splitlines())
    print(f"  ✅ 文档 {lines_count} 行，图片 {len(url_map)} 张")

    # Step 5: 写临时文件
    tmp_md = html_path.parent / f"{html_path.stem}_rich_docs.md"
    tmp_md.write_text(md_content, encoding="utf-8")

    # Step 6: 上传
    print(f"\n📤 上传到 Docs...")
    result = push_mod.push(str(tmp_md), skip_images=True)
    try:
        tmp_md.unlink()
    except Exception:
        pass

    if result.get("success"):
        return {
            "success": True, "url": result["url"],
            "docId": result.get("docId", ""),
            "shots": len(shots), "uploaded_images": len(url_map),
            "doc_lines": lines_count,
        }
    return {"success": False, "error": result.get("error", "上传失败")}


# ─── CLI ─────────────────────────────────────────────────────────────────────

def main():
    import argparse
    parser = argparse.ArgumentParser(description="HTML 看板 → 图文并茂 Docs 文档")
    parser.add_argument("html", help="HTML 文件路径")
    parser.add_argument("--title", "-t", help="文档标题")
    parser.add_argument("--no-screenshot", action="store_true")
    parser.add_argument("--width", type=int, default=1440)
    args = parser.parse_args()

    result = push_rich_docs(
        Path(args.html),
        title=args.title,
        skip_screenshot=args.no_screenshot,
        viewport_width=args.width,
    )
    if result["success"]:
        print(f"\n✅ 上传成功！文档 {result.get('doc_lines')} 行，截图 {result.get('shots')} 张")
        print(f"🔗 {result['url']}")
    else:
        print(f"\n❌ {result['error']}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
