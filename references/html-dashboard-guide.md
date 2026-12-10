# HTML Dashboard Guide

Complete guide for generating beautiful, interactive HTML dashboards from Excel/CSV data.
Style aesthetics: [zarazhangrui/frontend-slides](https://github.com/zarazhangrui/frontend-slides) — 12 curated themes.

---

## Core Requirements (NON-NEGOTIABLE)

1. **Zero external dependencies** — all CSS/JS inline, except Chart.js CDN
2. **Responsive** — works at 1280px, 1024px, 768px
3. **Distinctive design** — use theme from `references/style-presets.md`, never generic AI aesthetics
4. **Anti-slop rules**:
   - NEVER use Inter, Roboto, Arial as display fonts
   - NEVER use `#6366f1` (generic indigo) or purple gradients on white
   - NEVER center everything with equal padding
   - ALWAYS use `clamp()` for font sizes and spacing
   - ALWAYS use `calc(-1 * clamp(...))` to negate, never `-clamp(...)` (silently ignored)

---

## HTML Dashboard Structure

```html
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard Title</title>
<!-- Theme font: replace with chosen theme -->
<link href="https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;800&display=swap" rel="stylesheet">
<!-- Chart.js: ONLY allowed external dependency -->
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<style>
/* ──────────────────────────────────────────
   MANDATORY BASE (apply to all dashboards)
   ────────────────────────────────────────── */
*, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
html { font-size: clamp(14px, 1.5vw, 18px); }

/* Theme CSS variables (from style-presets.md) */
:root {
    /* Example: Electric Studio theme */
    --bg-dark: #0a0a0a;
    --bg-white: #ffffff;
    --accent-blue: #4361ee;
    --text-dark: #0a0a0a;
    --text-light: #ffffff;
    --text-secondary: rgba(255,255,255,0.65);
    --font-display: 'Manrope', sans-serif;
    --font-body: 'Manrope', sans-serif;
}

@media (prefers-reduced-motion: reduce) {
    *, *::before, *::after {
        animation-duration: 0.01ms !important;
        transition-duration: 0.01ms !important;
    }
}

/* ──────────────────────────────────────────
   LAYOUT
   ────────────────────────────────────────── */
body {
    font-family: var(--font-body);
    background: var(--bg-dark);
    color: var(--text-light);
    min-height: 100vh;
}

.dashboard {
    max-width: 1400px;
    margin: 0 auto;
    padding: clamp(1rem, 3vw, 2.5rem);
}

/* ──────────────────────────────────────────
   KPI CARDS
   ────────────────────────────────────────── */
.kpi-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
    gap: clamp(0.75rem, 2vw, 1.5rem);
    margin-bottom: clamp(1.5rem, 4vw, 3rem);
}

.kpi-card {
    background: rgba(255,255,255,0.05);
    border: 1px solid rgba(255,255,255,0.1);
    border-radius: 12px;
    padding: clamp(1rem, 2.5vw, 1.75rem);
    position: relative;
    overflow: hidden;
}

.kpi-card::before {
    content: '';
    position: absolute;
    top: 0; left: 0;
    width: 4px; height: 100%;
    background: var(--accent-blue);
}

.kpi-label {
    font-size: clamp(0.7rem, 1vw, 0.85rem);
    color: var(--text-secondary);
    text-transform: uppercase;
    letter-spacing: 0.08em;
    margin-bottom: 0.5rem;
}

.kpi-value {
    font-family: var(--font-display);
    font-size: clamp(1.5rem, 3vw, 2.5rem);
    font-weight: 800;
    line-height: 1;
}

.kpi-trend {
    font-size: clamp(0.7rem, 1vw, 0.85rem);
    margin-top: 0.4rem;
}
.kpi-trend.up { color: #70AD47; }
.kpi-trend.down { color: #FF5722; }

/* ──────────────────────────────────────────
   CHART GRID
   ────────────────────────────────────────── */
.chart-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(400px, 1fr));
    gap: clamp(1rem, 2.5vw, 2rem);
}

.chart-card {
    background: rgba(255,255,255,0.04);
    border: 1px solid rgba(255,255,255,0.08);
    border-radius: 16px;
    padding: clamp(1rem, 2.5vw, 2rem);
}

.chart-title {
    font-family: var(--font-display);
    font-size: clamp(0.9rem, 1.5vw, 1.1rem);
    font-weight: 700;
    margin-bottom: 1.25rem;
    color: var(--text-light);
}

.chart-container {
    position: relative;
    height: clamp(200px, 25vh, 320px);
}

/* ──────────────────────────────────────────
   TABLE
   ────────────────────────────────────────── */
.data-table {
    width: 100%;
    border-collapse: collapse;
    margin-top: 1rem;
    font-size: clamp(0.75rem, 1.1vw, 0.9rem);
}

.data-table th {
    background: var(--accent-blue);
    color: white;
    padding: 0.75rem 1rem;
    text-align: left;
    font-weight: 700;
    font-size: clamp(0.65rem, 0.9vw, 0.8rem);
    text-transform: uppercase;
    letter-spacing: 0.05em;
}

.data-table td {
    padding: 0.6rem 1rem;
    border-bottom: 1px solid rgba(255,255,255,0.06);
    color: var(--text-light);
}

.data-table tr:nth-child(even) td {
    background: rgba(255,255,255,0.03);
}

.data-table tr:hover td {
    background: rgba(67, 97, 238, 0.15);
    transition: background 0.2s ease;
}
</style>
</head>
<body>
<div class="dashboard">

    <!-- Header -->
    <header style="margin-bottom: clamp(1.5rem,4vw,3rem)">
        <p style="font-size:clamp(0.7rem,1vw,0.85rem); text-transform:uppercase; letter-spacing:0.1em; color:var(--text-secondary); margin-bottom:0.5rem">DATA REPORT · 2026</p>
        <h1 style="font-family:var(--font-display); font-size:clamp(1.8rem,4vw,3.2rem); font-weight:800; line-height:1.1">Dashboard Title</h1>
        <p style="color:var(--text-secondary); margin-top:0.5rem; font-size:clamp(0.8rem,1.2vw,1rem)">Subtitle description here</p>
    </header>

    <!-- KPI Cards -->
    <div class="kpi-grid">
        <div class="kpi-card">
            <div class="kpi-label">Total Revenue</div>
            <div class="kpi-value" data-target="1234567">0</div>
            <div class="kpi-trend up">↑ +12.3% vs prior year</div>
        </div>
        <!-- More KPI cards... -->
    </div>

    <!-- Charts -->
    <div class="chart-grid">
        <div class="chart-card">
            <div class="chart-title">Revenue by Category</div>
            <div class="chart-container">
                <canvas id="chart-bar"></canvas>
            </div>
        </div>
        <div class="chart-card">
            <div class="chart-title">Monthly Trend</div>
            <div class="chart-container">
                <canvas id="chart-line"></canvas>
            </div>
        </div>
    </div>

</div>

<script>
/* ── KPI Counter Animation ── */
function animateCounter(el) {
    const target = parseInt(el.dataset.target);
    const duration = 1200;
    const start = performance.now();
    const formatter = new Intl.NumberFormat('zh-CN');
    
    function update(now) {
        const progress = Math.min((now - start) / duration, 1);
        const eased = 1 - Math.pow(1 - progress, 3);
        el.textContent = formatter.format(Math.round(target * eased));
        if (progress < 1) requestAnimationFrame(update);
    }
    requestAnimationFrame(update);
}

// Trigger on scroll (Intersection Observer)
const observer = new IntersectionObserver((entries) => {
    entries.forEach(entry => {
        if (entry.isIntersecting) {
            entry.target.querySelectorAll('[data-target]').forEach(animateCounter);
            observer.unobserve(entry.target);
        }
    });
}, { threshold: 0.3 });
document.querySelectorAll('.kpi-grid').forEach(el => observer.observe(el));

/* ── Chart.js Theme ── */
const THEME = {
    primary: '#4361ee',
    secondary: '#70AD47',
    tertiary: '#ED7D31',
    accent: '#FF5722',
    text: 'rgba(255,255,255,0.8)',
    grid: 'rgba(255,255,255,0.08)',
    tooltip: {
        backgroundColor: '#1a1a2e',
        titleColor: '#ffffff',
        bodyColor: 'rgba(255,255,255,0.8)',
        borderColor: '#4361ee',
        borderWidth: 1,
        cornerRadius: 8,
        padding: 12,
    }
};

Chart.defaults.color = THEME.text;
Chart.defaults.borderColor = THEME.grid;
Chart.defaults.font.family = 'Manrope, sans-serif';

/* ── Bar Chart ── */
new Chart(document.getElementById('chart-bar'), {
    type: 'bar',
    data: {
        labels: ['Category A', 'Category B', 'Category C', 'Category D'],
        datasets: [{
            label: 'Value',
            data: [120, 85, 200, 140],
            backgroundColor: [THEME.primary, THEME.secondary, THEME.tertiary, THEME.accent],
            borderRadius: 6,
            borderSkipped: false,
        }]
    },
    options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: { display: false },
            tooltip: { ...THEME.tooltip }
        },
        scales: {
            x: { grid: { display: false } },
            y: { grid: { color: THEME.grid } }
        }
    }
});

/* ── Line Chart ── */
new Chart(document.getElementById('chart-line'), {
    type: 'line',
    data: {
        labels: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'],
        datasets: [{
            label: 'Monthly',
            data: [65, 78, 90, 85, 110, 125],
            borderColor: THEME.primary,
            backgroundColor: 'rgba(67,97,238,0.1)',
            fill: true,
            tension: 0.4,
            pointRadius: 4,
            pointHoverRadius: 7,
        }]
    },
    options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: { display: false },
            tooltip: { ...THEME.tooltip }
        },
        scales: {
            x: { grid: { display: false } },
            y: { grid: { color: THEME.grid } }
        }
    }
});
</script>
</body>
</html>
```

---

## Data-to-HTML Mapping Rules

### KPI Cards
- Identify numeric summary metrics (totals, averages, counts, percentages)
- Each major metric → one KPI card
- Include trend indicator if comparison data available
- Animate values with counter on scroll

### Chart Type Selection

| Data Type | Chart Type | Chart.js type |
|---|---|---|
| Category comparison | Bar | `'bar'` |
| Time series / trend | Line | `'line'` |
| Part-to-whole (≤6 items) | Doughnut | `'doughnut'` |
| Distribution | Bar (histogram bins) | `'bar'` |
| Correlation | Scatter | `'scatter'` |
| Multi-series comparison | Grouped bar | `'bar'` (multiple datasets) |
| Stacked proportions | Stacked bar | `'bar'` + `stacked: true` |
| Radar / ability profile | Radar | `'radar'` |

### Table Rendering
- Show raw data in `.data-table` when row count ≤ 50
- For larger datasets, show top 10 + "showing top 10 of N" note
- Add hover highlight: `transition: background 0.2s ease`
- Sort rows by most important column (descending)

### Color Palette by Theme

| Theme | Primary | Secondary | Accent |
|---|---|---|---|
| Electric Studio | `#4361ee` | `#70AD47` | `#FF5722` |
| Bold Signal | `#FF5722` | `#ffffff` | `#FFC107` |
| Creative Voltage | `#0066ff` | `#d4ff00` | `#ff6b35` |
| Dark Botanical | `#d4a574` | `#e8b4b8` | `#c9b896` |
| Notebook Tabs | `#98d4bb` | `#c7b8ea` | `#f4b8c5` |
| Neon Cyber | `#00ffcc` | `#ff00aa` | `#ffffff` |
| Terminal Green | `#39d353` | `#00ff88` | `#ffffff` |

---

## Python Script Usage

```bash
# Generate HTML from Excel
python3 <skill_directory>/scripts/excel_to_html.py data.xlsx output.html

# Choose theme
python3 <skill_directory>/scripts/excel_to_html.py data.xlsx output.html --theme electric-studio

# Available themes: electric-studio, bold-signal, creative-voltage, dark-botanical,
#                   notebook-tabs, pastel-geometry, neon-cyber, terminal-green,
#                   swiss-modern, paper-ink, vintage-editorial, split-pastel
```

---

## Tab Panel + ECharts: Resize Fix (MANDATORY)

**Problem**: ECharts charts initialized inside `display:none` panels have zero width/height. After switching tabs, charts render incorrectly until the window is manually resized.

**Root cause**: `echarts.init()` reads the container's computed size at init time. Hidden panels have `offsetWidth === 0`.

**Solution — apply to ALL tab-based dashboards using ECharts:**

```js
// 1. Register all chart instances globally
const chartInstances = [];

function initChart(id, option) {
  const el = document.getElementById(id);
  if (!el) return;
  const chart = echarts.init(el);
  chart.setOption({ ...chartDefaults, ...option });
  chartInstances.push(chart);           // ← register
  window.addEventListener('resize', () => chart.resize());
}

// 2. On tab switch: render new panels OR resize existing ones
function switchTab(name) {
  // ... show/hide panels ...
  const panel = document.getElementById(`panel-${name}`);
  panel.classList.add('active');

  if (!rendered.has(name)) {
    rendered.add(name);
    panels[name]();                     // first render
  } else {
    // Re-calculate sizes after panel becomes visible
    requestAnimationFrame(() => {
      panel.querySelectorAll('[id^="chart-"]').forEach(el => {
        const instance = echarts.getInstanceByDom(el);
        if (instance) instance.resize();
      });
    });
  }
}
```

**Key points:**
- Use `requestAnimationFrame` to wait for the DOM to finish applying `display:block`
- Use `echarts.getInstanceByDom(el)` to retrieve existing instances by DOM element
- Do NOT call `resize()` synchronously before the panel is visible

**If using Chart.js instead of ECharts:**
```js
// Chart.js: set responsive:true + maintainAspectRatio:false, then on tab switch:
requestAnimationFrame(() => {
  panel.querySelectorAll('canvas').forEach(canvas => {
    const chart = Chart.getChart(canvas);
    if (chart) chart.resize();
  });
});
```

---

## Interactive Features Checklist

- [ ] KPI counter animation (scroll-triggered)
- [ ] Chart.js / ECharts interactive tooltips
- [ ] Table row hover highlight
- [ ] Responsive grid (auto-fit columns)
- [ ] **Tab panel resize fix** (ECharts/Chart.js in hidden panels) ← NEW, MANDATORY
- [ ] `prefers-reduced-motion` support

---

## Responsive Breakpoints

```css
/* Chart grid: 2 columns → 1 column */
@media (max-width: 768px) {
    .chart-grid { grid-template-columns: 1fr; }
    .kpi-grid { grid-template-columns: repeat(2, 1fr); }
}

@media (max-width: 480px) {
    .kpi-grid { grid-template-columns: 1fr; }
}
```
