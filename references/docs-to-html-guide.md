# Docs → HTML Report Guide

Convert Docs URL (快手内网) or Markdown files into beautiful, shareable HTML reports.
Style aesthetics: [zarazhangrui/frontend-slides](https://github.com/zarazhangrui/frontend-slides)

---

## Workflow Overview

```
Docs URL / .md File
      ↓
  [1] Pull content (docs-shuttle pull_cdp.py if Docs URL)
      ↓
  [2] Parse structure (headings → sections, tables → charts, numbers → KPIs)
      ↓
  [3] Choose theme (ask user or default to Notebook Tabs for documents)
      ↓
  [4] Generate HTML (docs_to_html.py or inline generation)
      ↓
  [5] Open in browser
```

---

## Step 1: Pull Docs Content

```bash
# For Docs URL (quickshu internal)
python3 ~/.codeflicker/internal/skills/docs-shuttle/scripts/pull_cdp.py \
    "https://docs.corp.kuaishou.com/k/home/XXX/fcYYY" \
    -o doc.md

# For local .md or .docx
# .md: read directly
# .docx: pandoc --track-changes=all doc.docx -o doc.md
```

---

## Step 2: Parse Document Structure

Read the markdown and identify:

### Content Type Mapping

| Markdown Element | HTML Output |
|---|---|
| `# H1` | Page title / cover |
| `## H2` | Section with card layout |
| `### H3` | Subsection with accent header |
| Table with numbers | Chart + data table |
| `- bullet list` | Feature cards / insight list |
| Numbers ≥ 3 digits | KPI indicator candidates |
| `> blockquote` | Pull quote with accent |
| Images `![](path)` | Embedded image |
| Code blocks | Monospace code display |

### KPI Detection (Auto)
Look for patterns like:
- `总计: X,XXX`
- `占比: XX%`
- `同比/环比: +/-XX%`
- Any cell in a table that's a pure number

### Metric Extraction Rules
```python
import re

def extract_kpis(text):
    """Find numeric KPIs in markdown text"""
    patterns = [
        r'(\d[\d,]+)\s*(件|次|人|个|万|亿)',  # counts
        r'(\d+\.?\d*)\s*%',                    # percentages
        r'(\d+\.?\d*)\s*[xX倍]',               # multiples
        r'(\d[\d,]+)\s*(PD|元|万元)',           # cost/effort
        r'NPS[\s:：]+(\d+\.?\d*)\s*%',         # NPS
    ]
    kpis = []
    for pattern in patterns:
        matches = re.findall(pattern, text)
        kpis.extend(matches)
    return kpis
```

---

## Step 3: Choose Theme

> ⚠️ **先判断文档类型，再选主题：**
>
> | 文档内容特征 | 输出范式 | 推荐主题 |
> |---|---|---|
> | 数据复盘/汇报/数字密集 | **仪表盘** → 参见 Step 4a | `enterprise-design` |
> | 叙事/政策/技术文档 | **文档流** → 参见 Step 4b | 按下表选 |
>
> **仪表盘路径直接跳到 Step 4a，不运行 `docs_to_html.py`。**

| Document Type | Recommended Theme |
|---|---|
| **Business / Enterprise report** | **Enterprise Design** (`enterprise-design`) |
| **Project retrospective / data review** | **Enterprise Design** (`enterprise-design`) + **仪表盘路径** |
| HR / culture report | Notebook Tabs (`notebook-tabs`) |
| Executive presentation | Electric Studio (`electric-studio`) |
| Technical analysis | Terminal Green (`terminal-green`) |
| Annual report | Dark Botanical (`dark-botanical`) |
| Research / narrative | Paper & Ink (`paper-ink`) |
| General / default | Light Business (`light-business`) |

---

## Step 4: HTML Generation

### Step 4a: 仪表盘路径（数据复盘/汇报类 — **推荐**）

> ⚠️ **不运行任何脚本**，AI 直接手写完整 ECharts HTML 文件。
> 
> 仪表盘路径适用于：含 KPI、ROI、流程单量、人力表格、复盘数据等数字密集文档。

**核心步骤：**
1. 读取 doc.md，提取所有数字、表格、章节标题
2. 打开 `examples/dashboard-template.html`，作为结构蓝本
3. 替换 `<title>`、`.header`（标题 + KPI 元数据）
4. 替换各 Tab 面板的 HTML（表格 + 图表占位 `<div>`）
5. 替换各 `render*()` 函数中的 `data: [...]`（精确手工数字）
6. 根据文档章节调整 Tab 数量和 `PANELS` 对象

**仪表盘强制规范（不可妥协）：**
- ✅ 图表引擎：ECharts 5.4.3（禁用 Chart.js）
- ✅ 布局：`max-width: 1440px` 全宽，多 Tab 粘性导航
- ✅ 所有数字手工精确填入，不依赖 Markdown 自动解析
- ✅ 使用 EA 全局常量（`EA`, `C`, `EA_LEG_BAR`, `fmtAxis` 等）
- ✅ 保留 Tab resize fix（`setTimeout resize`，已在模板中）
- ✅ 每个 `series` 必须有 `name` 属性
- ✅ 颜色在 `series` 级别设置，不在 `data item` 级别设置

```html
<!--
  仪表盘 HTML 的核心骨架（参照 examples/dashboard-template.html）

  文档类型：数据复盘 / 数据汇报
  图表引擎：ECharts 5.4.3
  主题：EA 企业设计（enterprise-design）
  布局：1440px 全宽 + 多 Tab 粘性导航
-->
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>[项目名称] 数据复盘</title>
<script src="https://cdn.jsdelivr.net/npm/echarts@5.4.3/dist/echarts.min.js"></script>
<style>
/* §1 EA 主题变量 */
:root {
  --ea-c1: #207EFA; --ea-c2: #0AD4E1; --ea-c3: #12CF8B; --ea-c4: #8558FF;
  --ea-c6: #FCC036; --ea-c7: #F8963D;
  --ea-accent: #207EFA; --ea-accent-light: rgba(32,126,250,0.08);
  --ea-bg: #F5F7FA; --ea-surface: #FFFFFF; --ea-surface2: #EEF3FA; --ea-border: #D8E6F5;
  --ea-text: #1A1D28; --ea-text2: #5C6066; --ea-text3: #9BA3AF;
  --ea-header-bg: linear-gradient(135deg, #0C63FA 0%, #207EFA 55%, #5A9DFF 100%);
}
/* §2-15 完整 CSS 见 examples/dashboard-template.html */
/* ... */
</style>
</head>
<body>

<!-- Header：手工填入精确数字 -->
<div class="header">
  <div class="header-badge">📊 DATA RETROSPECTIVE · 2026</div>
  <h1>[项目名] <span>[关键词]</span> 数据复盘</h1>
  <div class="header-meta">
    <div class="hmi"><div class="hmi-label">核心指标</div><div class="hmi-value hl">X,XXX</div></div>
    <!-- ... -->
  </div>
</div>

<!-- Tab 导航（粘性） -->
<div class="nav">
  <div class="nav-tab active" data-panel="overview">项目概览</div>
  <div class="nav-tab" data-panel="data">使用数据</div>
  <!-- 按文档章节增减 Tab -->
</div>

<div class="container">
  <!-- 各面板（参照 dashboard-template.html 的 panel-* 结构） -->
</div>

<script>
/* 完整 ECharts 常量见 dashboard-template.html §A */
const EA = ['#207EFA','#0AD4E1','#12CF8B','#8558FF','#FCC036','#F8963D'];
const C  = { b:'#207EFA', g:'#12CF8B', a:'#FCC036', o:'#F8963D', p:'#8558FF', t:'#0AD4E1' };
/* ... EA_LEG_BAR / fmtAxis / fmtItem / CHARTS / ic() ... */

function renderOverview() {
  ic('c-roi-bar', {
    /* 精确数据手工填入 */
    series: [{ name:'整体ROI', type:'bar', data: [1.40, 1.65, ...], itemStyle:{color:C.b} }]
  });
}

/* Tab 切换 + resize fix（必须保留）*/
const PANELS = { overview: renderOverview, data: renderData /* ... */ };
const RENDERED = new Set();
function switchTab(name) { /* ... */ }
document.querySelectorAll('.nav-tab').forEach(t => t.addEventListener('click', () => switchTab(t.dataset.panel)));
renderOverview(); RENDERED.add('overview');
</script>
</body>
</html>
```

---

### Step 4b: 文档流路径（叙事/技术/政策文档）

```bash
python3 <skill_directory>/scripts/docs_to_html.py doc.md output.html --theme enterprise-design
```

#### Or Generate Inline (document-flow style)

Use this structure for **non-data narrative documents** only:

```html
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Document Title</title>
<!-- EA 企业设计主题字体 -->
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
<!-- ⚠️ 文档流用 Chart.js；仪表盘路径必须用 ECharts -->
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<style>
/* EA 企业设计主题（文档流版）*/
*, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
html { font-size: clamp(13px, 1.4vw, 17px); }

:root {
    --bg-outer: #eef2f8;
    --bg-page: #ffffff;
    --text-primary: #1f2329;
    --text-secondary: #646a73;
    --font-display: 'Inter', 'PingFang SC', sans-serif;
    --font-body: 'Inter', 'PingFang SC', sans-serif;
    --accent: #207EFA;
    --accent-light: rgba(32,126,250,0.08);
    --border: #d8e6f5;
    --chart-colors: #207EFA,#12CF8B,#FCC036,#8558FF,#0AD4E1,#F8963D;
}

body {
    font-family: var(--font-body);
    background: var(--bg-outer);
    color: var(--text-primary);
    min-height: 100vh;
    padding: clamp(1rem, 3vw, 2.5rem);
}

/* 文档容器（860px，文档流，非仪表盘）*/
.paper {
    background: var(--bg-page);
    max-width: 860px;
    margin: 0 auto;
    padding: clamp(2rem, 5vw, 4rem);
    border-radius: 8px;
    box-shadow: 0 1px 8px rgba(32,126,250,0.08);
}
</style>
</head>
<body>
<div class="paper">
    <header>
        <h1>Document Title</h1>
    </header>
    <!-- Content sections... -->
</div>
</body>
</html>
```

---

## Table → Chart Conversion Rules

### Detect Chartable Tables
A table is chartable when:
- First column = category/name (strings)
- Other columns = numeric values
- Row count ≤ 20

### Automatic Chart Type Assignment (Priority Order)

`_infer_chart_type()` follows a **strict priority decision tree**. The order matters — higher-priority rules must fire before broader fallback rules.

| Priority | Condition | Chart type |
|---|---|---|
| 1 | Header contains target/plan/actual keywords + exactly 2 numeric cols | `bar-diff` 差值图 |
| 2 | Header/col names contain min/Q1/median/Q3/max | `boxplot` 箱型图 |
| 3 | Header contains 热力/heatmap/矩阵/交叉 keywords | `heatmap` 热力图 |
| 4 | Has date column **or** header contains 趋势/trend/年份/time/date/日期/时间 + multi numeric cols | `area-stacked` 堆叠面积图 |
| 5 | Same as above + single numeric col | `line` 折线图 |
| 6 | Header contains 玫瑰/季节/风向/polar keywords + 1 numeric col | `polar` 玫瑰图 |
| 7 | Header contains 漏斗/转化/阶段 + 1 numeric col | `funnel` 漏斗图 |
| 8 | Header contains 瀑布/变化/增减 + 1 numeric col | `waterfall` 瀑布图 |
| 9 | Exactly 2 numeric cols, 0 string cols | `scatter` 散点图 |
| 10 | Exactly 3 numeric cols, 0 string cols | `bubble` 气泡图 |
| 11 | Header contains 性别/男/女 + 2 numeric cols | `butterfly` 蝴蝶图 |
| 12 | 1 numeric col + values are ratio/percentage + ≤6 rows | `doughnut` 圆环图 |
| 13 | 1 numeric col | `bar-h` 水平条形图 |
| 14 | Multi numeric cols, all percent, row totals ≈ 100% | `bar-stacked` 堆叠柱 |
| 15 | Header contains 评分/能力/维度 + ≤6 rows | `radar` 雷达图 |
| 16 | ≥5 numeric cols + 1 string col (matrix shape) | `heatmap` 热力图（结构触发） |
| 17 | All other multi-numeric-col tables | `bar-grouped` 分组柱 |

### ⚠️ Known Pitfalls — Learned from Bugs

**1. 差值图（bar-diff）的定义和触发条件**
- ❌ 错误理解：差值图 = 「目标 vs 实际」双柱对比图（2个数字列）
- ✅ 正确定义：差值图是 **Diverging Bar Chart（发散条形图）**，展示单一指标的正负偏差，数据本身含正负值，从中心轴向两侧延伸
- ✅ 正确触发：**1个数字列** + 值有正有负 + 列名含「变化/增长/增减/同比/环比/偏差/diff/change/delta/growth/variance」
- ✅ 正确渲染：`indexAxis:'y'`（水平方向）+ 正值一种颜色/负值另一种颜色 + X轴包含0刻度线
- 典型场景：同比增长率（有涨有跌）、各部门盈亏、超额/缺口分析
- ❌ 错误：用 `len(num_cols) >= 3 and len(str_only_cols) == 1` 触发热力图，把所有多维表都判断为热力图
- ✅ 正确：热力图纯结构触发必须要求 `≥5个数字列`（典型矩阵），且优先级放在 bar-grouped 兜底前而不是时间序列前
- ✅ 正确：关键词触发（热力/heatmap/矩阵/交叉）优先级高于时间序列检测

**2. `is_trend` 正则不能包含「季度」「周」**
- ❌ 错误：`is_trend = re.search(r'趋势|trend|季度|周|...')` 会把「第一季度/第二季度」和「周一/周二」的列名当成时间轴触发 area-stacked
- ✅ 正确：「季度」「周」是分类维度不是时间轴，应从 `is_trend` 正则中移除
- `is_trend` 应只保留：`趋势|trend|年份|time|date|日期|时间`
- 月份列名（`1月/2月`）由单独的 `has_month_cols = re.search(r'(?<![一二三四第])\d+月', header_text)` 处理

**3. 瀑布图末行（合计/期末）必须从0起始**
- ❌ 错误：对所有行统一用 `base = min(running, running+v)` 计算浮动起点，导致末行（期末余额）悬浮，与第一行视觉高度不一致
- ✅ 正确：首行和末行均为「锚点柱」，`base = 0`，`height = abs(v)`，只有中间变化行才用浮动起点
- 逻辑：`is_anchor = (idx == 0 or idx == total_rows - 1)`，锚点柱用中性色，正变化用绿色，负变化用红色

**4. 箱型图 hover 应按区域展示单条信息，而不是一次展示所有五数值**
- ❌ 错误：一个覆盖整行的透明 hit-area rect，hover 后弹出包含 min/Q1/median/Q3/max 五行的 tooltip
- ✅ 正确：每行拆分为 5 个精确 hit-area（左须/Q1边/中位线/Q3边/右须），每个 rect 的 `data-val` 只存储对应的单条信息；tooltip 只显示当前位置的一个数值 + 颜色圆点

**5. SVG 图表（热力图/箱型图）容器高度和字号必须与 Chart.js 图表对齐**
- ❌ 错误：用固定像素 `box_w=180, font-size="11"` 导致在大容器里字号显得巨大，与其他图表不同量级
- ✅ 正确：`viewBox` 逻辑宽度固定 500，`preserveAspectRatio="none"` 撑满容器宽度；`font-size="12"` 在 500 逻辑坐标下等比缩放；容器高度用 `clamp(min, vh, max)` 与柱状图策略一致

**6. `_detect_col_types` 会把「第一季度」识别为 number 类型**
- 原因：`_try_parse_num` 可能解析汉字数字，导致「第一季度」被认为是数字列，影响 `date_cols_t` 判断
- ✅ 缓解：`is_trend` 不含「季度」后，即使 col_type 判断偏差，也不会触发时间序列

**7. 雷达图数据方向反了，退化成折线图**
- ❌ 错误：雷达图复用通用 `for di, vc in enumerate(num_cols)` 循环，把**每个维度列当一个 dataset**，`labels` 只有行名（如「小明/小红」2个点），雷达图退化成竖线
- ✅ 正确：雷达图数据方向必须**转置**：
  - `labels` = 各维度列名（技术能力/沟通能力/…）→ 作为雷达轴标签
  - 每个 `dataset` = 一行数据（每个候选人的全部评分 = 一条闭合雷达线）
- 实现：在通用循环前单独处理 `radar` 类型，`continue` 跳过通用循环
- scales 配置：`scales:{r:{grid:{color:GRID_COLOR},pointLabels:{...},ticks:{display:false}}}`（不是 x/y 轴）

**8. 堆叠柱状图的 borderRadius 必须按 segment 位置分配**
- ❌ 错误：所有 segment 统一 `borderRadius:0` 或只给顶部加圆角，导致柱子整体视觉割裂或底部/顶部都是直角
- ✅ 正确：用对象格式 `{topLeft, topRight, bottomLeft, bottomRight}` 按位置精确控制：
  - **底部 segment（`di==0`）**：`{topLeft:0, topRight:0, bottomLeft:4, bottomRight:4}`
  - **顶部 segment（`di==total-1`）**：`{topLeft:4, topRight:4, bottomLeft:0, bottomRight:0}`
  - **中间 segment**：`0`（全直角，与相邻段无缝衔接）
- 柱宽适配：每个 dataset 加 `barPercentage:0.6, categoryPercentage:0.7`，与普通柱状图保持视觉一致

### Color Assignment by Theme
- **Notebook Tabs**: Use tab colors `#98d4bb`, `#c7b8ea`, `#f4b8c5`, `#a8d8ea`, `#ffe6a7`
- **Electric Studio**: Use `#4361ee`, `rgba(67,97,238,0.6)`, `rgba(67,97,238,0.3)`
- **Bold Signal**: Use `#FF5722`, `#ffffff`, `rgba(255,87,34,0.5)`

---

## HTML → Excel Export

Extract tables from the generated HTML back to Excel:

```python
import pandas as pd

# pandas can parse HTML tables
tables = pd.read_html('report.html')
with pd.ExcelWriter('extracted_data.xlsx', engine='openpyxl') as writer:
    for i, table in enumerate(tables):
        table.to_excel(writer, sheet_name=f'Table_{i+1}', index=False)
print(f"Extracted {len(tables)} tables to Excel")
```
