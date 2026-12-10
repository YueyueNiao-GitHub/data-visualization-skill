---
name: 基础版可视化skill
description: "Use this skill whenever the user wants to: (1) work with Excel/CSV/TSV spreadsheet files (.xlsx, .xls, .csv), (2) work with Word documents (.docx, .doc), (3) generate interactive HTML dashboards or visual reports from data, (4) convert Docs/Markdown documents to beautiful HTML pages, (5) export HTML data back to Excel, (6) upload HTML dashboard screenshots to Docs documents. Triggers include: Excel, spreadsheet, '表格', '.xlsx', '.csv', 'dashboard', 'HTML报告', 'HTML可视化', 'docs转html', '数据看板', '生成网页', '数据分析', '生成报告', '导出图表', '截图', '上传文档'. Do NOT trigger for PDFs (use pdf skill), Google Sheets API, or pure database pipeline tasks."
version: 3.2.0
---

# Data Analysis Suite v3.2

Unified skill for the full data-to-presentation pipeline:
**Excel/CSV → Pandas Analysis → Interactive HTML Dashboard → Screenshot → Docs Report (with embedded visuals)**

## What's New in v3.2
- **企业设计主题**：新增 `enterprise-design`（EA 008 Figma 设计系统 9 种 SeriesColor）和 `light-business` 主题，并设为 CLI 默认主题；`excel_to_html.py` 主题总数扩展至 15 种
- **SVG 传递机制重构**：漏斗图渲染由脆弱的 `__SVG__` 字符串拼接改为类型安全的字典返回，彻底消除 title 含 `|` 时的解析崩溃
- **蝴蝶图决策层修复**：新增「男/女/male/female/before/after」关键词检测，2 数值列场景正确识别蝴蝶图
- **混合图阈值校准**：量纲差异阈值从 ≥10 倍调整为 ≥100 倍（按列绝对最大值比较），减少误判
- **全面质量整改**：SKILL.md 渲染引擎说明、图表速查表、决策树阈值与实际代码完全对齐；清理废弃 CSS；版本号统一

## What's New in v3.1
- **批次A图表补全（17种）**：`excel_to_html.py` 新增 funnel/waterfall/radar/stackedArea/groupedBar/groupedLine/mixed/butterfly/histogram/bar-diff 共 10 种图表渲染
- **多系列决策树**：新增 `_build_multi_series_chart()` / `_build_histogram_chart()` / `analyze_dataframe()` 多系列识别逻辑（stackedArea/groupedLine/mixed/radar/groupedBar）
- **智能图表选型决策树**：完整 3 步决策逻辑，文档与代码对齐

## What's New in v3.0
- **ECharts 编码规范章节**：新增 7 条企业设计主题强制规范
  - 图例颜色必须在 series 级（不可在 data item 级）
  - 每个 series 必须有 `name` 属性
  - WCAG 对比度：柱内标注色随背景深浅自动切换（`lblColor()` 辅助函数）
  - 堆叠图总量标注只在最后一层 series，禁用 `p.componentIndex`
  - 横向堆叠条图合计标注用 `position:'right'`
  - 图例图标按图表类型区分（circle/roundRect/line）
  - AI 模块标题对齐 section-title 排版规范（16px/500，bar 换 AI 紫色 `var(--p)`）

## What's New in v2.8
- **AI 洞察独立 Tab**：AI 分析内容不再嵌入各数据 Tab 内部（移除行内折叠面板），统一集中到末尾独立「🤖 AI 洞察」Tab 呈现
- AI Tab 包含：Tab 说明头 + 核心结论卡片区 + 数据质量说明 + 各板块可折叠深度分析 + 行动建议

## What's New in v2.7
- **图表库固定为 ECharts**：移除图表库询问，ECharts 为唯一默认选项，不再询问用户
- **AI 数据分析模式**：新增 Q2「是否需要 AI 数据分析与洞察」配置项

## What's New in v2.6
- **Pre-flight Config Wizard**：生成 HTML/Docs 前询问用户配置项
- **Tab Resize Fix**：带 Tab 的 HTML 报告切换时 ECharts 图表自动 resize

## What's New in v2.5
- **`push_rich_docs.py` v2.5**：图文并茂 Docs 文档，截图按语义就近插入，图文紧贴

---

## ⚡ PRE-FLIGHT CONFIG WIZARD (MANDATORY)

**Before generating ANY HTML dashboard or Docs report**, you MUST call `ask_user_questions` to collect user preferences. Do NOT skip this step.

**图表库固定规则**：始终使用 **ECharts**（`echarts@5.4.3` CDN）。不询问用户图表库选择。

### When to trigger

Trigger the wizard whenever the output is one of:
- Interactive HTML dashboard / report
- Docs document with visual content
- Any multi-section visual output

### Required questions (always ask BOTH)

Call `ask_user_questions` with **2 questions**:

#### Q1: Color Theme (ALWAYS ask)

共 13 种风格，展示前 5 个具名选项 + 1 个随机选项（**企业设计主题**作为第一推荐）：

```
Question: "请选择报告的视觉主题风格（共 13 种）："
Options:
  - label: "浅色 · 企业设计"
    description: "EA 企业设计系统配色，专业清晰，适合企业内部报告"
    isRecommended: true
  - label: "浅色 · 商务简约"
    description: "白底蓝调，清晰大方，适合日常汇报与分享"
  - label: "深色 · 强力信号"
    description: "深底橙红焦点卡，视觉冲击强，适合高管汇报"
  - label: "深色 · 科技电光"
    description: "深底蓝紫，分栏布局，适合科技/产品演示"
  - label: "浅色 · 笔记本标签"
    description: "米白纸感，彩色标签栏，适合结构化详细报告"
  - label: "🎲 随机惊喜（13 种随机）"
    description: "从全部 13 种风格中随机选一种"
```

**随机选项处理规则**：用户选"随机惊喜"时，从以下 13 种中随机选取 1 种：
1. 浅色 · 企业设计（`enterprise-design`）
2. 浅色 · 商务简约（`light-business`）
3. 深色 · 强力信号（`bold-signal`）
4. 深色 · 科技电光（`electric-studio`）
5. 深色 · 创意电压（`creative-voltage`）
6. 深色 · 暗黑植物（`dark-botanical`）
7. 浅色 · 笔记本标签（`notebook-tabs`）
8. 浅色 · 马卡龙几何（`pastel-geometry`）
9. 浅色 · 彩虹分割（`split-pastel`）
10. 浅色 · 复古编辑室（`vintage-editorial`）
11. 深色 · 霓虹赛博（`neon-cyber`）
12. 深色 · 终端绿屏（`terminal-green`）
13. 浅色 · 瑞士极简（`swiss-modern`）

在报告头部或 Console 中注明：「本次随机选用：[主题中文名]」。

#### Q2: AI 数据分析（ALWAYS ask）
```
Question: "是否需要 AI 进行数据分析？"
Options:
  - label: "需要"
    description: "AI 自动分析数据，提炼趋势、异常与结论，插入洞察模块"
  - label: "不需要"
    description: "仅做图表与数据可视化展示"
    isRecommended: true
```

### Theme → Config Mapping（全部 13 种）

| 中文名 | Theme Key | 背景色 | 主色 | 风格说明 |
|---|---|---|---|---|
| 浅色 · 企业设计 | `enterprise-design` | `#FFFFFF` | `#207EFA` | EA企业设计系统，专业图表配色 |
| 浅色 · 商务简约 | `light-business` | `#f5f7fa` | `#2563eb` | 白底蓝调，通用汇报 |
| 深色 · 强力信号 | `bold-signal` | `#1a1a1a` | `#FF5722` | 橙红焦点卡，高管汇报 |
| 深色 · 科技电光 | `electric-studio` | `#0a0a0a` | `#4361ee` | 蓝紫分栏，科技产品 |
| 深色 · 创意电压 | `creative-voltage` | `#1a1a2e` | `#d4ff00` | 蓝底荧光黄，创新激进 |
| 深色 · 暗黑植物 | `dark-botanical` | `#0f0f0f` | `#d4a574` | 暖棕优雅，年报文化 |
| 浅色 · 笔记本标签 | `notebook-tabs` | `#f8f6f1` | `#98d4bb` | 米白纸感，结构化报告 |
| 浅色 · 马卡龙几何 | `pastel-geometry` | `#c8d9e6` | `#9b8dc4` | 柔粉蓝，团队/调研 |
| 浅色 · 彩虹分割 | `split-pastel` | `#f5e6dc` | `#7c6aad` | 暖粉拼接，创意轻松 |
| 浅色 · 复古编辑室 | `vintage-editorial` | `#f5f3ee` | `#e8d4c0` | 奶油文艺，叙事报告 |
| 深色 · 霓虹赛博 | `neon-cyber` | `#0a0f1c` | `#00ffcc` | 霓虹发光，未来科技 |
| 深色 · 终端绿屏 | `terminal-green` | `#0d1117` | `#39d353` | 命令行美学，开发者 |
| 浅色 · 瑞士极简 | `swiss-modern` | `#ffffff` | `#ff3300` | 纯白极简，包豪斯 |

Full CSS variables for each theme: `references/style-presets.md`

> ⚠️ **企业设计主题单独维护**：`enterprise-design` 的所有样式变量、组件色、交互状态色均在独立文件中管理，**不在此处修改**。
> 文件路径：`references/theme-enterprise-design.css`
> 该文件按 Section 分区，直接修改对应 Section 即可，改动不影响其他 13 种主题。

#### 企业设计主题（`enterprise-design`）完整色板

来源：EA 008 / 业务组件 / 数据图表 Figma 设计系统（node-id: 2558-36021）

**分类色（SeriesColor，图表序列配色，按优先级排序）：**
```
SeriesColor01: #207EFA  — 主蓝（Clear Blue，主色）
SeriesColor02: #0AD4E1  — 青色（Aztec Turquoise）
SeriesColor03: #12CF8B  — 翠绿（Retro Lime）
SeriesColor04: #8558FF  — 紫色（Purple Honeycreeper）
SeriesColor05: #5A49C3  — 深紫（Dragonlord Purple）
SeriesColor06: #FCC036  — 金黄（Fall Gold）
SeriesColor07: #F8963D  — 橙色（Chat Orange）
SeriesColor08: #A2B8EF  — 浅蓝（Wondrous Wisteria）
SeriesColor09: #4A588F  — 深蓝灰（Canyon Iris）
```

**CSS Variables（enterprise-design 主题）— 直接复制进 `<style>` 块：**

```css
/* ===== EA 企业设计主题 CSS Variables ===== */
:root {
  /* 背景与表面 */
  --bg: #F5F7FA;
  --surface: #FFFFFF;
  --surface2: #EEF3FA;
  --border: #D8E6F5;

  /* 主色 Clear Blue */
  --accent: #207EFA;
  --accent-light: #8AB5FF;
  --accent-dark: #0C63FA;

  /* 语义色（同时作为图表序列色变量）*/
  --g: #12CF8B;   /* Retro Lime — success */
  --a: #FCC036;   /* Fall Gold — warning */
  --r: #F8963D;   /* Chat Orange — danger */
  --p: #8558FF;   /* Purple Honeycreeper — AI/special */
  --t: #0AD4E1;   /* Aztec Turquoise — info */
  --d: #5A49C3;   /* Dragonlord Purple */
  --s: #A2B8EF;   /* Wondrous Wisteria */
  --k: #4A588F;   /* Canyon Iris */

  /* 文字 */
  --text:  #1A1D28;
  --text2: #5C6066;
  --text3: #9BA3AF;
}

/* ===== Section Title（来源：Figma 2403-85659）===== */
.section-title {
  font-size: 16px;
  font-weight: 500;                /* ⚠️ 500，不是 700 */
  color: #1F2329;
  line-height: 20px;
  margin-bottom: 16px;
  display: flex;
  align-items: center;
  gap: 8px;
  font-family: 'PingFang SC', 'Hiragino Sans GB', sans-serif;
}
.section-title::before {
  content: '';
  display: block;
  flex-shrink: 0;
  width: 4px;                      /* ⚠️ 4px，不是 3px */
  height: 16px;
  background: #0C63FA;             /* ⚠️ accent-dark，不是 accent */
  border-radius: 1px;              /* ⚠️ 1px，不是 2px */
}

/* ===== Chart Title（来源：Figma 2558-42205）===== */
.chart-title {
  font-size: 16px;
  font-weight: 500;                /* ⚠️ 500，不是 700 */
  color: #1F2329;
  margin-bottom: 14px;
  font-family: 'PingFang SC', 'Hiragino Sans GB', sans-serif;
  /* ⚠️ 不加 ::before 左边彩条 */
}

/* ===== Data Table（来源：Figma 2403-85660）===== */
.data-table { width: 100%; border-collapse: collapse; font-size: 14px; font-family: 'PingFang SC','Hiragino Sans GB',sans-serif; }
.data-table th { background: #F8F9FB; color: #5C6066; font-weight: 400; text-align: left; padding: 14px 16px; height: 48px; font-size: 14px; line-height: 20px; white-space: nowrap; border-bottom: none; }
.data-table td { padding: 14px 16px; height: 48px; box-shadow: inset 0 -1px rgba(31,35,41,0.08); color: #1F2329; font-size: 14px; line-height: 20px; font-weight: 400; background: #fff; }
.data-table tr:last-child td { box-shadow: none; }
.data-table tr:hover td { background: rgba(31,35,41,0.03); }
.data-table .hlr td { background: rgba(32,126,250,0.04); font-weight: 600; }

/* ===== AI 模块标题（对齐 section-title，bar 换紫色）===== */
.ai-summary-title {
  font-size: 16px; font-weight: 500; color: #1F2329; line-height: 20px;
  margin-bottom: 16px; display: flex; align-items: center; gap: 8px;
  font-family: 'PingFang SC', 'Hiragino Sans GB', sans-serif;
}
.ai-summary-title::before {
  content: ''; display: block; flex-shrink: 0;
  width: 4px; height: 16px; background: var(--p); border-radius: 1px; /* AI 紫色 */
}
.ai-section-title {
  font-size: 16px; font-weight: 500; color: #1F2329;
  display: flex; align-items: center; gap: 8px;
  font-family: 'PingFang SC', 'Hiragino Sans GB', sans-serif;
}
```

**ECharts JS 模板 — 直接复制进 `<script>` 块开头：**

```javascript
/* ===== EA 颜色常量 ===== */
const EA = ['#207EFA','#0AD4E1','#12CF8B','#8558FF','#5A49C3','#FCC036','#F8963D','#A2B8EF','#4A588F'];
const C = {
  b:'#207EFA', g:'#12CF8B', a:'#FCC036', r:'#F8963D',
  p:'#8558FF', t:'#0AD4E1', d:'#5A49C3', s:'#A2B8EF', k:'#4A588F'
};

/* ===== WCAG 对比度：柱面标注色（position:'inside' 时使用）===== */
const LBL = {
  [C.b]:'#fff', [C.g]:'#fff', [C.a]:'#1F2329', [C.r]:'#fff',
  [C.p]:'#fff', [C.t]:'#1F2329', [C.d]:'#fff', [C.s]:'#1F2329', [C.k]:'#fff'
};
function lblColor(hex){ return LBL[hex]||'#fff'; }
// 注意：position:'top'（柱外）统一用 '#5C6066'，不需要 lblColor

/* ===== ECharts 图例（按图表类型选用）===== */
const EA_LEGEND_BASE = {
  textStyle:{ fontSize:12, fontWeight:'normal', fontFamily:'PingFang SC,sans-serif', color:'#1F2329' },
  inactiveColor:'rgba(31,35,41,0.2)', itemGap:16, itemWidth:14, itemHeight:8, selectedMode:true,
  pageIconSize:10, pageIconColor:'#5C6066', pageIconInactiveColor:'#D8E6F5',
  pageTextStyle:{ fontSize:12, fontFamily:'DIN Alternate,DIN Alternate Bold,sans-serif', fontWeight:'bold', color:'#5C6066' }
};
const EA_LEGEND      = {...EA_LEGEND_BASE, icon:'circle'};    // 饼/环图
const EA_LEGEND_BAR  = {...EA_LEGEND_BASE, icon:'roundRect'}; // 柱/条图
const EA_LEGEND_LINE = {...EA_LEGEND_BASE, icon:'line'};      // 折线/混合图

/* ===== Tooltip（来源：EA Figma 5239-21618）===== */
const TT_CSS = 'background:#fff;border:0.5px solid rgba(31,35,41,0.12);border-radius:4px;box-shadow:0 6px 14px rgba(31,35,41,0.12);padding:0;min-width:140px;';
function fmtItem(params){
  const color=params.color||'#999';
  return `<div style="${TT_CSS}"><div style="padding:12px 16px;">
    <div style="font-size:12px;font-weight:500;font-family:'PingFang SC',sans-serif;color:#1F2329;margin-bottom:8px;">${params.name}</div>
    <div style="display:flex;align-items:center;justify-content:space-between;gap:24px;">
      <div style="display:flex;align-items:center;gap:6px;">
        <span style="display:inline-block;width:8px;height:8px;border-radius:50%;background:${color};flex-shrink:0;"></span>
        <span style="font-size:12px;font-weight:400;font-family:'PingFang SC',sans-serif;color:#5C6066;">${params.seriesName}</span>
      </div>
      <span style="font-size:12px;font-weight:700;font-family:'DIN Alternate','DIN Alternate Bold',sans-serif;color:#5C6066;">${params.value}</span>
    </div>
  </div></div>`;
}
function fmtAxis(paramsArr){
  if(!Array.isArray(paramsArr)) paramsArr=[paramsArr];
  const title=paramsArr[0]&&paramsArr[0].axisValue!=null?paramsArr[0].axisValue:(paramsArr[0]&&paramsArr[0].name);
  const rows=paramsArr.map(p=>{
    const clr=p.color||'#999';
    return `<div style="display:flex;align-items:center;justify-content:space-between;gap:24px;margin-top:6px;">
      <div style="display:flex;align-items:center;gap:6px;">
        <span style="display:inline-block;width:8px;height:8px;border-radius:50%;background:${clr};flex-shrink:0;"></span>
        <span style="font-size:12px;font-weight:400;font-family:'PingFang SC',sans-serif;color:#5C6066;">${p.seriesName}</span>
      </div>
      <span style="font-size:12px;font-weight:700;font-family:'DIN Alternate','DIN Alternate Bold',sans-serif;color:#5C6066;">${p.value}</span>
    </div>`;
  }).join('');
  return `<div style="${TT_CSS}"><div style="padding:12px 16px;">
    <div style="font-size:12px;font-weight:500;font-family:'PingFang SC',sans-serif;color:#1F2329;margin-bottom:2px;">${title}</div>
    ${rows}
  </div></div>`;
}
// 挂入全局默认配置
const CD = {
  tooltip:{ backgroundColor:'transparent', borderColor:'transparent', borderWidth:0, extraCssText:TT_CSS, padding:0 },
  grid:{ top:40, right:20, bottom:40, left:60, containLabel:true }
};
```

---

### ⚡ ECharts 编码规范（enterprise-design 强制 checklist）

> ⚠️ **上方 CSS+JS 模板已包含所有常量定义（`C`、`LBL`、`lblColor`、`EA_LEGEND*`、`fmtAxis`、`fmtItem`）**
> 生成每个图表时，**必须逐项核查以下 8 条规则**：

| # | 规则 | 常见错误 |
|---|------|--------|
| ✅ 1 | **颜色写在 series 级** `series.itemStyle.color` | 写在 `data[i].itemStyle.color` → 图例色块变灰 |
| ✅ 2 | **每个 series 必须有 `name`** | 缺 name → tooltip 显示 series0/series1 |
| ✅ 3 | **`position:'inside'` 用 `lblColor(C.x)`** | 深色底用白字，亮色底用深字 |
| ✅ 4 | **`position:'top'` 统一用 `#5C6066`** | 不受背景影响，无需 lblColor |
| ✅ 5 | **堆叠图只在最后一层显示总量** | 其他层 `label:{show:false}` |
| ✅ 6 | **禁用 `p.componentIndex`** | 该属性不稳定，直接在最后 series 配 label |
| ✅ 7 | **横向堆叠 `position:'right'`** | 合计值显示在条形末尾 |
| ✅ 8 | **图例图标按类型** | 饼→circle；柱→roundRect；线→line |

**完整柱图 series 写法示例（含堆叠）：**

```javascript
// ✅ 多系列柱图
{ name: '分销达人', type: 'bar', barMaxWidth: 36,
  itemStyle: { color: C.b, borderRadius: [4,4,0,0] },  // series 级颜色
  data: [68, 75, 42, 58],
  label: { show: true, position: 'top', color: '#5C6066', fontSize: 11 }
}

// ✅ 堆叠柱图（3层，只有最后一层标注总量）
series: [
  { name: '直播渠道', type: 'bar', stack: 't', itemStyle: { color: C.g },
    data: [320,380,410,450,520,490,560], label: { show: false } },
  { name: '分享裂变', type: 'bar', stack: 't', itemStyle: { color: C.b },
    data: [540,590,620,680,720,700,780], label: { show: false } },
  { name: 'P页渠道',  type: 'bar', stack: 't', itemStyle: { color: C.a },
    data: [80,90,100,110,120,105,130],
    label: { show: true, position: 'top', color: '#5C6066', fontSize: 10,
      formatter: p => { const t=[940,1060,1130,1240,1360,1295,1470]; return t[p.dataIndex].toLocaleString(); }
    }
  }
]

// ✅ 饼/环图（series 级颜色，fmtItem tooltip）
{ type: 'pie', radius: ['40%','68%'],
  data: [
    { name: '直播', value: 38.3, itemStyle: { color: C.b } },
    { name: '裂变', value: 50.5, itemStyle: { color: C.g } },
    { name: 'P页',  value: 11.2, itemStyle: { color: C.a } }
  ]
}
```

---

### Skip conditions

You MAY skip the wizard ONLY if:
1. The user has **already specified** a theme in their message (e.g., "用深色主题")
2. The user explicitly says "直接生成" / "skip" / "just do it"
3. This is a **re-generation** in the same conversation with the same settings

Default fallback when skipped: **浅色 · 商务简约** + **不需要 AI 分析**

---

## 🧭 智能图表选型决策树

> 在生成 HTML 仪表板时，依据数据结构自动选择最合适的图表类型。此逻辑也可作为 AI 手动判断的参考依据。

### STEP 1 · 特殊结构优先检测（最高优先级）

| 条件 | 输出图表 | 备选 |
|------|---------|------|
| 行数 = 1，含数值列 | **仪表盘 Gauge** (ECharts) | KPI 卡片 |
| 列名含 `funnel/转化/阶段/stage/step` | **漏斗图 Funnel** (SVG 自绘) | — |
| 列名含 `waterfall/瀑布` + 正负值 | **瀑布图 Waterfall** (Chart.js) | — |
| 2数值列且含 `男/女/male/female/before/after` | **蝴蝶图 Butterfly** (Chart.js) | 分组柱状图 |
| 数值含正负混合 | **差值图 bar-diff** (Chart.js) | 水平柱 |
| 含 `score/rating/评分/能力` 且类别≤6 | **雷达图 Radar** (Chart.js) | 分组柱状图 |
| 列名含 `source/target/from/to` | **桑基图 Sankey** ⏳ 批次B（当前降级为水平柱） | — |
| 含 `min/Q1/median/Q3/max` 结构 | **箱线图 Box Plot** ⏳ 批次B（当前降级为水平柱） | — |
| 含 `start/begin/开始` + `end/finish/结束` + 任务列 | **甘特图 Gantt** ⏳ 批次B（当前降级为水平柱） | — |

> 以上均不满足 → 进入 STEP 2

---

### STEP 2 · 通用列结构判断

**▸ 纯数值数据（类别列 = 0）**

| 数值列数量 | 主推荐 | 备选 |
|-----------|--------|------|
| 2 | 散点图 Scatter | — |
| 3 | 气泡图 Bubble（第3维=气泡大小） | 散点图 |
| ≥4 | 热力图 Heatmap（相关性矩阵） | — |

**▸ 1类别列 + 1数值列**

| 条件 | 主推荐 | 备选 |
|------|--------|------|
| X轴含时间关键词（year/month/date/季/月/年…） | 折线图 Line | 面积图 / 柱状图 |
| 类别数 ≤ 3 | 环形图 Doughnut | 饼图 / 柱状图 |
| 类别数 4–6 | 环形图 Doughnut | 柱状图 |
| 类别数 6–12 | 水平柱状图 | 柱状图 |

**▸ 1类别列 + ≥3数值列（值域相近 <200）**

含 `score/rating/performance/评分/能力` 关键词，或各数值列范围均 <200 → **雷达图 Radar** (ECharts)；备选：分组柱状图 / 热力图

**▸ 1时间列 + 多数值列（多系列宽表）**

| 时间点数 | 主推荐 | 备选 |
|---------|--------|------|
| ≤ 3（年度） | **分组柱状图** | 折线图 / 堆叠面积图 |
| 4–12（季/月度） | **折线图** | 分组柱状图 / 堆叠面积图 / 堆叠柱状图 |
| > 12（日/周） | **折线图** | 堆叠面积图 |
| 数值列量纲差异 ≥100倍（按列绝对最大值之比） | **混合图 Mixed**（双轴） | 折线图 |

---

### STEP 3 · 2类别列 + 1数值列（按优先级逐条匹配，首个命中即输出）

| 优先级 | 判断条件 | 主推荐 | 备选 |
|--------|---------|--------|------|
| ① | col1含时间词 && col2含品类词 && 存在重复值 | **堆叠面积图** | 堆叠柱状图 |
| ② | 1时间列 + 1分类列，分类 2~8组，时间点≥3 | **分组折线图（长表）groupedLineLong** | 堆叠柱状图 |
| ③ | 含层级词（`region/category/dept/area/zone`…）或 子类数 ≥ 父类数 | **树图 Treemap** (ECharts) | 旭日图 / 堆叠柱状图 |
| ④ | 含网络词（`source/target/from/to`） | **桑基图 Sankey** | — |
| ⑤ | 双向对称分类（男/女、A组/B组） | **蝴蝶图 Butterfly** | 分组柱状图 |

---

### 图表与渲染引擎速查

> **引擎说明**：`excel_to_html.py` / `docs_to_html.py` 使用 **Chart.js 4.4.0**（含 SVG 自绘）；ECharts 仅在 `generate_echarts_html.py` 中使用（批次 B 计划迁移）。

| 图表 | 引擎 | 状态 | 最佳场景 |
|------|------|------|--------|
| 折线图 Line | Chart.js | ✅ | 时序趋势，时间点 ≥ 4 |
| 面积图 Area | Chart.js | ✅ | 强调变化幅度 |
| 柱状图 Bar | Chart.js | ✅ | ≤5类精确对比 |
| 水平柱状图 | Chart.js | ✅ | 6–12类/长标签 |
| 分组柱状图 groupedBar | Chart.js | ✅ | 多系列并排；年度数据 |
| 堆叠柱状图 stackedBar | Chart.js | ✅ | 总量+构成，强调合计 |
| 堆叠面积图 stackedArea | Chart.js | ✅ | 多品类趋势+构成 |
| 分组折线图 groupedLine | Chart.js | ✅ | 1时间列+≥2数值列宽表 |
| 混合图 mixed | Chart.js | ✅ | 量纲差异≥100倍，双Y轴 |
| 饼图 Pie | Chart.js | ✅ | ≤3类占比 |
| 环形图 Doughnut | Chart.js | ✅ | ≤6类占比 |
| 散点图 Scatter | Chart.js | ✅ | 2维变量相关性 |
| 气泡图 Bubble | Chart.js | ✅ | 3维关系 |
| 蝴蝶图 Butterfly | Chart.js | ✅ | 双向对称对比（男/女等） |
| 瀑布图 Waterfall | Chart.js | ✅ | 财务增减分析 |
| 雷达图 Radar | Chart.js | ✅ | 多维能力评估（含score关键词）|
| 直方图 Histogram | Chart.js | ✅ | 单数值列频率分布 |
| 差值图 bar-diff | Chart.js | ✅ | 正负混合，同比差异 |
| 漏斗图 Funnel | SVG 自绘 | ✅ | 转化流程分析 |
| 热力图 Heatmap | Chart.js | ✅ (docs_to_html) | 矩阵数据 |
| 箱线图 Box Plot | Chart.js | ✅ (docs_to_html) | 五数统计分布 |
| 树图 Treemap | ECharts | ⏳ 批次B | 层级构成占比 |
| 旭日图 Sunburst | ECharts | ⏳ 批次B | 层级占比（圆形） |
| 桑基图 Sankey | ECharts | ⏳ 批次B（当前降级为水平柱）| 流向关系 |
| 仪表盘 Gauge | ECharts | ⏳ 批次B（当前降级为 KPI卡）| 单KPI进度监控 |
| 玫瑰/极坐标 Polar | ECharts | ⏳ 批次B | 周期性分布 |
| 词云 WordCloud | ECharts | ⏳ 批次B | 词频分析 |
| 甘特图 Gantt | ECharts | ⏳ 批次B | 任务时间线 |
| 小提琴图 Violin | ECharts | ⏳ 批次B | 分布密度 |

---

## 🤖 AI ANALYSIS MODE (When user selects "需要 · AI 深度分析")

When the user chooses AI analysis mode, you MUST perform **deep data analysis BEFORE generating any HTML/Docs**. The output includes both interactive charts AND rich AI-generated insight content.

### Step 1: Data Comprehension Pass

Before writing any HTML, read all data and answer these questions internally:
1. **What is the data about?** — domain, time range, key metrics
2. **What are the trends?** — increasing, decreasing, cyclical, flat
3. **What are the anomalies?** — outliers, sudden spikes/drops, missing data
4. **What comparisons exist?** — segments, categories, before/after, A vs B
5. **What is the headline finding?** — the single most important insight
6. **What are the actionable implications?** — what should the reader DO based on this data?

### Step 2: Generate the Dedicated "🤖 AI 洞察" Tab

**核心规则**：AI 分析内容统一放入一个独立 Tab，**不插入数据 Tab 内部**。这样避免打扰数据阅读体验，让分析内容有专属的展示空间。

#### Tab 布局结构

在 Nav 末尾新增一个特殊样式的 Tab：
```html
<!-- Nav 末尾添加 -->
<div class="nav-tab ai-tab" data-panel="ai">🤖 AI 洞察</div>
```

AI 洞察 Tab 的内容结构（按顺序）：

```
① Tab 说明头（AI Tab Header）
   ├── AI 图标 + 标题：「[报告名] AI 分析报告」
   ├── 说明：「基于文档原始数据自动提炼，包含趋势分析、渠道对比、异常识别与行动建议」
   └── 免责声明：「AI 分析基于文档内容推断，估算数据仅供参考」

② 核心结论区（3–5条 Bullet Cards）
   ├── 每条结论用卡片呈现（带颜色顶边：绿/蓝/琥珀/紫/红）
   ├── 包含：结论标题 + 具体数字 + 业务解读
   └── 数字必须高亮（.hn / .hp / .hw 颜色类）

③ 数据质量说明（如有）
   └── 用 .ai-data-warning 卡片说明数据局限性

④ 分板块分析（可折叠，每个原始数据 Tab 对应一个折叠区）
   ├── 默认第一个展开，其余折叠
   ├── 每个折叠区包含：趋势 / 对比洞察 / 异常 / 行动建议
   └── 行动建议用 .ai-rec-bar 统一样式呈现
```

#### HTML 参考结构

```html
<!-- AI Tab Panel -->
<div class="panel" id="panel-ai">

  <!-- ① 说明头 -->
  <div class="ai-tab-header">
    <div class="ai-tab-icon">🤖</div>
    <div class="ai-tab-header-text">
      <div><span class="ai-badge">AI 数据洞察</span></div>
      <h2>[报告标题] AI 分析报告</h2>
      <p>基于文档原始数据自动提炼，包含趋势分析、渠道对比、异常识别与行动建议。数字化表述，结论可追溯。</p>
      <div class="ai-disclaimer">⚠️ AI 分析基于文档内容推断，估算数据仅供参考，请以原始数据为准。</div>
    </div>
  </div>

  <!-- ② 核心结论 -->
  <div class="ai-summary-section">
    <div class="ai-summary-title">📌 核心结论</div>
    <div class="ai-bullets">
      <div class="ai-bullet t-green">
        <div class="ai-bullet-icon">📈</div>
        <h4>[结论标题]</h4>
        <p>[数字化描述，关键数字用 <span class="hn">色彩高亮</span>]</p>
      </div>
      <!-- 更多结论卡片... -->
    </div>
  </div>

  <!-- ③ 数据质量说明（可选） -->
  <div class="ai-data-warning">
    <span>⚠️</span>
    <div><strong>数据质量说明</strong>：[具体限制描述]</div>
  </div>

  <!-- ④ 分板块分析 -->
  <div class="ai-summary-title">🔍 分板块深度分析</div>

  <div class="ai-section open" id="ais-[section1]">
    <div class="ai-section-header" onclick="toggleSection('ais-[section1]')">
      <div class="ai-section-title"><span>[emoji]</span> [板块名]<span class="ai-section-tag">[标签]</span></div>
      <span class="ai-toggle-btn">▼</span>
    </div>
    <div class="ai-section-body">
      <div class="ai-findings-grid">
        <div class="ai-finding">
          <div class="ai-finding-head"><span class="ai-finding-icon">📈</span><span class="ai-finding-label">趋势</span></div>
          <p>[分析内容]</p>
        </div>
        <div class="ai-finding">
          <div class="ai-finding-head"><span class="ai-finding-icon">🔍</span><span class="ai-finding-label">对比洞察</span></div>
          <p>[分析内容]</p>
        </div>
        <div class="ai-finding">
          <div class="ai-finding-head"><span class="ai-finding-icon">⚠️</span><span class="ai-finding-label">风险/异常</span></div>
          <p>[分析内容]</p>
        </div>
      </div>
      <div class="ai-rec-bar">
        <div class="ai-rec-title">💡 行动建议</div>
        <ul class="ai-rec-list">
          <li>[具体可执行建议]</li>
        </ul>
      </div>
    </div>
  </div>

</div>
```

#### AI Tab JS 要点

```javascript
// 1. AI Tab 不需要渲染 ECharts，panels 映射中设为 null
const PANELS = { ..., ai: null };

// 2. 折叠区切换函数
function toggleSection(id) {
  document.getElementById(id).classList.toggle('open');
}
```

### Step 3: AI Tab CSS (inject into `<style>`)

Add these CSS rules to support the AI 洞察 Tab components:

```css
/* === AI 洞察 Tab === */
/* Nav: AI tab special color */
.nav-tab.ai-tab { color: var(--p); }
.nav-tab.ai-tab.active { color: var(--p); border-bottom-color: var(--p); }
.nav-tab.ai-tab:hover { background: rgba(124,58,237,.04); }

/* Tab header */
.ai-tab-header { background: linear-gradient(135deg, rgba(124,58,237,.07) 0%, rgba(37,99,235,.05) 100%); border: 1px solid rgba(124,58,237,.18); border-radius: 14px; padding: 24px 28px; margin-bottom: 28px; display: flex; align-items: flex-start; gap: 16px; }
.ai-tab-icon { font-size: 32px; flex-shrink: 0; margin-top: 2px; }
.ai-tab-header-text h2 { font-size: 18px; font-weight: 800; color: var(--text); margin-bottom: 4px; }
.ai-tab-header-text p { font-size: 13px; color: var(--text2); line-height: 1.6; }
.ai-badge { background: rgba(124,58,237,.12); color: var(--p); border-radius: 6px; padding: 3px 10px; font-size: 12px; font-weight: 700; display: inline-flex; align-items: center; gap: 4px; }
.ai-disclaimer { font-size: 11px; color: var(--text3); margin-top: 6px; display: flex; align-items: center; gap: 4px; }

/* Summary section */
.ai-summary-section { margin-bottom: 32px; }
.ai-summary-title { font-size: 15px; font-weight: 700; color: var(--text); margin-bottom: 14px; display: flex; align-items: center; gap: 8px; }
.ai-summary-title::before { content: ''; display: block; width: 3px; height: 14px; background: var(--p); border-radius: 2px; }
.ai-bullets { display: grid; grid-template-columns: repeat(auto-fill, minmax(300px, 1fr)); gap: 12px; }
.ai-bullet { background: var(--surface); border: 1px solid var(--border); border-radius: 12px; padding: 16px 18px; box-shadow: 0 1px 3px rgba(0,0,0,.04); }
.ai-bullet-icon { font-size: 18px; margin-bottom: 8px; }
.ai-bullet h4 { font-size: 13px; font-weight: 700; color: var(--text); margin-bottom: 5px; }
.ai-bullet p { font-size: 12px; color: var(--text2); line-height: 1.7; }
.ai-bullet.t-green { border-top: 3px solid var(--g); }
.ai-bullet.t-blue { border-top: 3px solid var(--accent); }
.ai-bullet.t-amber { border-top: 3px solid var(--a); }
.ai-bullet.t-red { border-top: 3px solid var(--r); }
.ai-bullet.t-purple { border-top: 3px solid var(--p); }
.hn { color: var(--accent); font-weight: 700; }
.hp { color: var(--g); font-weight: 700; }
.hw { color: var(--a); font-weight: 700; }

/* Collapsible sections */
.ai-section { background: var(--surface); border: 1px solid var(--border); border-radius: 14px; margin-bottom: 16px; overflow: hidden; box-shadow: 0 1px 4px rgba(0,0,0,.05); }
.ai-section-header { padding: 16px 20px; background: linear-gradient(135deg, rgba(124,58,237,.05) 0%, rgba(37,99,235,.04) 100%); border-bottom: 1px solid var(--border); display: flex; align-items: center; justify-content: space-between; cursor: pointer; user-select: none; }
.ai-section-header:hover { background: linear-gradient(135deg, rgba(124,58,237,.09) 0%, rgba(37,99,235,.07) 100%); }
.ai-section-title { font-size: 16px; font-weight: 500; color: #1F2329; display: flex; align-items: center; gap: 8px; font-family: 'PingFang SC','Hiragino Sans GB',sans-serif; } /* ⚠️ 16px/500，对齐 section-title 规范 */
.ai-section-tag { background: rgba(124,58,237,.1); color: var(--p); border-radius: 4px; padding: 2px 8px; font-size: 11px; font-weight: 700; }
.ai-toggle-btn { font-size: 11px; color: var(--text3); transition: transform .2s; }
.ai-section.open .ai-toggle-btn { transform: rotate(180deg); }
.ai-section-body { display: none; padding: 20px; }
.ai-section.open .ai-section-body { display: block; }
.ai-findings-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(260px, 1fr)); gap: 12px; }
.ai-finding { background: var(--surface2); border-radius: 10px; padding: 14px 16px; border: 1px solid var(--border); }
.ai-finding-head { display: flex; align-items: center; gap: 6px; margin-bottom: 7px; }
.ai-finding-icon { font-size: 15px; flex-shrink: 0; }
.ai-finding-label { font-size: 12px; font-weight: 700; color: var(--text); }
.ai-finding p { font-size: 12px; color: var(--text2); line-height: 1.7; }

/* Data warning */
.ai-data-warning { background: rgba(217,119,6,.06); border: 1px solid rgba(217,119,6,.22); border-radius: 8px; padding: 12px 16px; font-size: 12px; color: var(--a); margin-bottom: 20px; display: flex; gap: 8px; align-items: flex-start; }

/* Recommendation bar */
.ai-rec-bar { background: linear-gradient(135deg, rgba(5,150,105,.07) 0%, rgba(37,99,235,.05) 100%); border: 1px solid rgba(5,150,105,.2); border-radius: 12px; padding: 16px 20px; margin-top: 16px; }
.ai-rec-title { font-size: 13px; font-weight: 700; color: var(--g); margin-bottom: 10px; display: flex; align-items: center; gap: 6px; }
.ai-rec-list { list-style: none; display: flex; flex-direction: column; gap: 7px; }
.ai-rec-list li { font-size: 12px; color: var(--text2); line-height: 1.65; display: flex; align-items: flex-start; gap: 6px; }
.ai-rec-list li::before { content: '→'; color: var(--g); font-weight: 700; flex-shrink: 0; margin-top: 1px; }
```

### Analysis Depth Guidelines

| Data Type | What to Analyze |
|---|---|
| Time series | Trend direction, growth rate, inflection points, seasonality |
| Category comparison | Ranking, top/bottom performers, gap analysis, concentration (top-N %) |
| Funnel / conversion | Drop-off rate at each step, biggest loss point, benchmark comparison |
| Distribution | Skewness, long tail analysis, segment dominance |
| KPI vs Target | Achievement rate, gap to target, risk of missing |
| Multi-dimensional | Correlation between metrics, segment-specific patterns |

### Output Format Rules (AI Analysis Mode)

1. **Quantify everything**: Always cite specific numbers, not vague descriptions
   - ✅ 「直播渠道线索量占比 38.3%，激活率约 30%，高于分享裂变 6pp」
   - ❌ 「直播渠道表现较好，激活率相对较高」

2. **Lead with the so-what**: Start with the business implication, then the data
   - ✅ 「推量后线索量预计翻 3.5x，需提前准备履约资源」
   - ❌ 「数据显示推量后日均线索 5000 条」

3. **Flag uncertainties**: If data is incomplete, note the limitation
   - 「受取数范围限制（3.18-3.24），转化率结论不代表全周期」

4. **Max 4 findings per Tab**: Keep insights focused and actionable

---

## Decision Tree

| Input | Output | Workflow |
|---|---|---|
| `.xlsx` / `.csv` | Analysis + Excel | **Excel Workflow** |
| `.xlsx` / `.csv` | Interactive HTML | **Excel → HTML Workflow** ⭐ |
| Docs URL / `.md` | Beautiful HTML | **Docs → HTML Workflow** ⭐ |
| HTML page | Docs + screenshots | **HTML → Docs Workflow** ⭐ |
| HTML page | `.xlsx` / `.csv` | **HTML → Excel Workflow** |
| `.xlsx` / `.csv` | Word `.docx` report | **Full Pipeline** |
| Docs URL | `.xlsx` data extract | **Docs → Excel Workflow** |

---

## Excel → HTML Dashboard Workflow ⭐

Generate a **single self-contained HTML file** (zero dependencies) with interactive charts, KPI cards, and beautiful styling from an Excel/CSV file.

### Step 1: Read Data
```python
import pandas as pd
df = pd.read_excel('data.xlsx')  # or pd.read_csv('data.csv')
```

### Step 2: Apply Theme
**⚠️ Theme is determined by the Pre-flight Config Wizard (above). Do NOT hardcode.**

| Wizard Choice | Background | Key Color |
|---|---|---|
| 浅色 · 商务简约 | `#f5f7fa` | `#2563eb` |
| 深色 · 科技感 | `#0a0a0a` | `#4361ee` |
| 浅色 · 编辑风 | `#f8f6f1` | `#98d4bb` |
| 深色 · 优雅高级 | `#0f0f0f` | `#d4a574` |

Full CSS variables: `references/style-presets.md`

### Step 3: Generate HTML

Use the Python script:
```bash
python3 <skill_directory>/scripts/excel_to_html.py data.xlsx output.html --theme electric-studio
```

### Step 4: HTML Requirements (NON-NEGOTIABLE)
- **渲染引擎**：`excel_to_html.py` 和 `docs_to_html.py` 使用 **Chart.js 4.4.0**（CDN，自包含）+ SVG 自绘（漏斗图）；`generate_echarts_html.py` 使用 **ECharts 5.4.3**（独立 ECharts 图表按需调用）
- **Tab resize fix**：Chart.js 使用 `chart.resize()` 而非 `echarts.getInstanceByDom()`
- **Zero external dependencies** — everything inline EXCEPT Chart.js / ECharts CDN
- **Responsive**: works at 1280px, 1024px, 768px
- **Interactive**: hover tooltips, chart switching, animated numbers
- **Distinctive design**: use theme from `references/style-presets.md`, NO generic AI aesthetics
- **Anti-slop**: no purple gradients, no card grids with equal padding
- **AI Analysis Mode**: if user selected "需要 · AI 深度分析", insert AI analysis components (see above)

Full HTML guide: `references/html-dashboard-guide.md`

---

## HTML → Docs Workflow (Rich Docs with Screenshots) ⭐

Convert an HTML Dashboard into a **图文并茂的 Docs 文档**。

### Step 1: Generate Rich Docs (推荐调用方式)

```python
import sys
sys.path.insert(0, "<skill_directory>/scripts")
from push_rich_docs import extract_html_data, build_rich_md
from pathlib import Path

# 从 HTML 提取结构化数据
data = extract_html_data(Path("output.html"))

# 生成 Markdown（含截图 URL 插入）
# 需先用 html_screenshot.py 截图并上传，获得 shots + url_map
```

或直接用：
```bash
python3 <skill_directory>/scripts/push_with_screenshots.py output.html doc.md --title "标题"
```

截图策略（`html_screenshot.py`）：
- **Tab 结构**（含 .panel/.tab）：逐 Tab 激活后分块截图
  - KPI 行 → 全宽截图
  - 图表卡片 ≤4 张 → 各自单独截（65% 宽）
  - 数据表格 → 全宽截图
  - 分析洞察文字卡片 → 88% 宽度
- **普通长页面**：按 h2 节点滚动截图

Full guide: `references/docs-to-html-guide.md`

---

## Docs → HTML + Screenshot Docs Workflow ⭐

Convert a Docs URL or Markdown file into:
1. A beautiful interactive **HTML Dashboard**
2. A **Docs document with embedded screenshots**

> ⚠️ **CRITICAL: 先判断文档类型，再选择输出范式**
> 
> | 文档内容特征 | 输出范式 | 核心工具 |
> |---|---|---|
> | 含大量 KPI 数字、ROI 数据、流程单量、人力表格、对比分析（复盘/汇报/数据报告）| **仪表盘（Dashboard）** | **手写 ECharts HTML**（全宽、多Tab） |
> | 叙事性文档、政策说明、技术方案、会议记录 | **文档流（Document）** | `docs_to_html.py` |
> | 混合型（既有数据也有叙事） | **仪表盘（Dashboard）** | 以数据展示为主，仪表盘优先 |
> 
> **仪表盘路径的强制要求（不可妥协）：**
> - ✅ 图表引擎：ECharts 5.4.3（禁止用 Chart.js）
> - ✅ 布局：`max-width: 1440px` 全宽，多 Tab 粘性导航
> - ✅ 所有数字手工精确填入，不依赖 Markdown 解析
> - ✅ 参照 `examples/dashboard-template.html` 完整结构生成
> - ✅ 保留 Tab resize fix（`setTimeout resize` 逻辑）
> - ✅ 使用 EA 企业设计主题颜色常量（`EA`, `C`, `EA_LEG_BAR` 等）

### Step 1: Pull Document
```bash
python3 ~/.codeflicker/internal/skills/docs-shuttle/scripts/pull_cdp.py <docs-url> -o doc.md
```

### Step 2a: 仪表盘路径（数据复盘/汇报类文档）

**不运行任何脚本**，AI 直接手写完整 ECharts HTML 文件：

1. 读取 doc.md，提取所有数字、表格、章节
2. 参照 `examples/dashboard-template.html` 的完整结构
3. 手工填入精确数据到各 render*() 函数的 `data: [...]`
4. 根据文档章节自定义 Tab 数量和名称
5. 输出单个 `.html` 文件，直接可用

```python
# 读 Markdown
with open('doc.md') as f:
    content = f.read()

# AI 参照 dashboard-template.html 手写输出 HTML
# （不调用 docs_to_html.py）
```

### Step 2b: 文档流路径（叙事/政策/技术文档）
```bash
python3 <skill_directory>/scripts/docs_to_html.py doc.md output.html --theme enterprise-design
```

### Step 3: Screenshot HTML + Push to Docs
```bash
python3 <skill_directory>/scripts/push_with_screenshots.py output.html doc.md --title "标题"
```

---

## HTML → Excel Export Workflow

Extract tabular data from an HTML file back to Excel:
```python
import pandas as pd
tables = pd.read_html('page.html')
for i, table in enumerate(tables):
    table.to_excel(f'extracted_table_{i}.xlsx', index=False)
```

---

## Excel Workflow (Core)

### Tool Selection
- **pandas**: data analysis, bulk operations, reading/writing
- **openpyxl**: formulas, formatting, Excel-specific features

### Critical Rule: Always Use Excel Formulas
```python
# WRONG
sheet['B10'] = df['Sales'].sum()   # hardcodes 5000
# CORRECT
sheet['B10'] = '=SUM(B2:B9)'      # stays dynamic
```

### Financial Model Color Coding
- Blue text (0,0,255): hardcoded inputs
- Black text (0,0,0): ALL formulas
- Green text (0,128,0): cross-sheet links

Full Excel reference: `references/xlsx-guide.md`

---

## Word Document Workflow (docx)

| Task | Tool |
|---|---|
| Read/analyze content | `pandoc --track-changes=all doc.docx -o out.md` |
| Create new document | `docx-js` (npm install -g docx) |
| Edit existing document | Unpack XML → edit → repack |

### Critical Rules
- Set page size explicitly: US Letter (12240 × 15840 DXA)
- Never use unicode bullets; use `LevelFormat.BULLET` + numbering config
- Tables: set `columnWidths` AND cell `width` (dual width required)
- Always `WidthType.DXA`, never `WidthType.PERCENTAGE`

Full Word reference: `references/docx-guide.md`

---

## Scripts Reference

| 脚本 | 功能 | 版本 | 渲染引擎 |
|---|---|---|---|
| `excel_to_html.py` | Excel/CSV → 精美交互式 HTML Dashboard | v3.2 | Chart.js 4.4.0 + SVG |
| `docs_to_html.py` | Docs/MD → 精美 HTML 报告 | v3.1 | Chart.js 4.4.0 + SVG |
| `chart_recommendation.py` | 图表决策引擎（3步判断，goal 识别） | v1.0 | — |
| `push_rich_docs.py` | HTML → 图文并茂 Docs 文档（含截图） | v2.5 | — |
| `push_with_screenshots.py` | 一键截图 + 上传 Docs | v2.1 | — |
| `html_screenshot.py` | HTML 分模块截图工具 | v2.1 | — |
| `generate_echarts_html.py` | ECharts 酷富 → 独立 HTML 图表页 | v1.0 | ECharts 5.4.3 |

---

## Dependencies

```bash
# Python
pip install pandas openpyxl matplotlib seaborn plotly xlsxwriter beautifulsoup4

# Node.js (for Word docs)
npm install -g docx

# System
# LibreOffice: formula recalculation
# pandoc: docx text extraction
# Playwright: HTML screenshots (pip install playwright && playwright install chromium)
```

---

## 版本历史

| 版本 | 日期 | 主要变更 |
|---|---|---|
| v3.2 | 2026-04-01 | 新增 `enterprise-design`/`light-business` 主题（总数 15 种）；SVG 传递机制重构（字典取代字符串拼接）；蝴蝶图决策修复；混合图阈值校准为 ≥100 倍；SKILL.md 全面文档/代码对齐整改 |
| v3.1 | 2026-04-01 | 批次A图表补全（17种可渲染）：funnel/waterfall/radar/stackedArea/groupedBar/groupedLine/mixed/butterfly/histogram/bar-diff；`docs_to_html.py` 扩展至 13 种图表 |
| v3.0 | 2026-04-01 | 新增 ECharts 编码规范（图例 series 级配色、WCAG 标注色、堆叠图总量逻辑）；`chart_recommendation.py` 决策引擎接入 `excel_to_html.py` |
| v2.9 | 2026-04-01 | 新增企业设计主题（`enterprise-design`）基线；Figma EA 008 SeriesColor 提取 |
| v2.8 | 2026-03-31 | AI 分析内容统一移入独立「🤖 AI 洞察」Tab，移除各 Tab 内行内分析面板 |
| v2.7 | 2026-03-31 | 新增 AI 数据分析模式；Pre-flight Config Wizard 配置引导 |
| v2.5 | 2026-03-30 | `push_rich_docs.py` v2.5：图文并茂升级，截图按语义就近插入 |
| v2.1 | 2026-03-29 | HTML 分模块截图 + 自动插入 Docs 文档 |
| v2.0 | 2026-03-28 | 合并 Excel/Docs/HTML 三条流水线 |
