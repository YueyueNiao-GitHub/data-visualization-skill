# Data Visualization Guide

Sources: davila7/claude-code-templates@plotly (23.8K GitHub stars), davila7/claude-code-templates@seaborn

## Library Selection

| Use Case | Library | Best For |
|---|---|---|
| Interactive charts, dashboards | **plotly** | Web output, HTML export, drill-down |
| Static analysis, reports | **matplotlib** | PNG export, publication quality |
| Statistical analysis | **seaborn** | Distribution plots, heatmaps, regression |
| React frontend | **recharts** | Live dashboards, real-time data |

## Plotly (Interactive)

```python
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import pandas as pd

df = pd.read_excel('data.xlsx')

# Bar chart
fig = px.bar(df, x='Category', y='Value', title='Analysis Results',
             color='Category', text='Value')
fig.update_traces(texttemplate='%{text:.2f}', textposition='outside')
fig.update_layout(xaxis_tickangle=-45)

# Line chart
fig = px.line(df, x='Date', y='Revenue', title='Revenue Trend',
              markers=True)

# Scatter plot with trendline
fig = px.scatter(df, x='X', y='Y', color='Group',
                 trendline='ols', title='Correlation Analysis')

# Pie chart
fig = px.pie(df, values='Value', names='Category',
             title='Distribution', hole=0.3)  # hole for donut

# Subplots (multiple charts)
fig = make_subplots(rows=2, cols=2,
    subplot_titles=['Bar', 'Line', 'Scatter', 'Pie'])
fig.add_trace(go.Bar(x=df['Category'], y=df['Value']), row=1, col=1)
fig.add_trace(go.Scatter(x=df['Date'], y=df['Revenue']), row=1, col=2)

# Export
fig.write_html('dashboard.html')      # Interactive HTML
fig.write_image('chart.png')          # Static PNG
fig.write_image('chart.pdf')          # PDF
```

### Plotly Layout Customization

```python
fig.update_layout(
    title={'text': 'Title', 'x': 0.5, 'xanchor': 'center'},
    plot_bgcolor='white',
    paper_bgcolor='white',
    showlegend=True,
    legend=dict(x=0, y=1, traceorder='normal'),
    margin=dict(l=50, r=50, t=80, b=50),
    font=dict(family='Arial', size=12),
    xaxis=dict(showgrid=True, gridcolor='#eee', title='X Axis'),
    yaxis=dict(showgrid=True, gridcolor='#eee', title='Y Axis'),
)

# Color scheme
colors = px.colors.qualitative.Set1  # or Pastel, Safe, Vivid
```

## Matplotlib (Static)

```python
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
import pandas as pd

# Style settings (always set at top)
plt.rcParams['font.family'] = 'Arial'
plt.rcParams['font.size'] = 11
plt.rcParams['axes.spines.top'] = False
plt.rcParams['axes.spines.right'] = False

fig, axes = plt.subplots(2, 2, figsize=(14, 10))

# Bar chart
ax = axes[0][0]
bars = ax.bar(df['Category'], df['Value'],
              color='#2196F3', edgecolor='white', linewidth=0.5)
ax.set_title('Category Analysis', fontsize=14, fontweight='bold', pad=15)
ax.set_xlabel('Category')
ax.set_ylabel('Value')
ax.tick_params(axis='x', rotation=45)
# Add value labels
for bar in bars:
    height = bar.get_height()
    ax.annotate(f'{height:.1f}',
                xy=(bar.get_x() + bar.get_width()/2, height),
                xytext=(0, 3), textcoords='offset points',
                ha='center', va='bottom', fontsize=9)

# Line chart
ax = axes[0][1]
ax.plot(df['Date'], df['Revenue'], 'b-o', linewidth=2,
        markersize=4, label='Revenue')
ax.fill_between(df['Date'], df['Revenue'], alpha=0.1)
ax.yaxis.set_major_formatter(mticker.FuncFormatter(
    lambda x, p: f'${x/1e6:.1f}M'))  # Currency formatting
ax.legend()

# Histogram
ax = axes[1][0]
ax.hist(df['Value'], bins=20, color='#4CAF50', edgecolor='white', linewidth=0.5)
ax.axvline(df['Value'].mean(), color='red', linestyle='--', label='Mean')
ax.legend()

# Save
plt.tight_layout(pad=3.0)
plt.savefig('output.png', dpi=150, bbox_inches='tight',
            facecolor='white', edgecolor='none')
plt.close()
```

## Seaborn (Statistical)

```python
import seaborn as sns
import matplotlib.pyplot as plt
import pandas as pd

# Style
sns.set_theme(style='whitegrid', palette='muted', font='Arial')

fig, axes = plt.subplots(2, 2, figsize=(14, 10))

# Distribution plot
sns.histplot(df['Value'], kde=True, ax=axes[0][0], color='#2196F3')
axes[0][0].set_title('Distribution')

# Box plot (outlier detection)
sns.boxplot(x='Category', y='Value', data=df, ax=axes[0][1],
            palette='Set2')
axes[0][1].set_title('Value by Category')
axes[0][1].tick_params(axis='x', rotation=45)

# Heatmap (correlation matrix)
corr = df.select_dtypes(include='number').corr()
mask = np.triu(np.ones_like(corr, dtype=bool))  # upper triangle
sns.heatmap(corr, mask=mask, annot=True, fmt='.2f', cmap='coolwarm',
            center=0, ax=axes[1][0], square=True)
axes[1][0].set_title('Correlation Matrix')

# Scatter with regression line
sns.regplot(x='X', y='Y', data=df, ax=axes[1][1],
            scatter_kws={'alpha': 0.5}, line_kws={'color': 'red'})
axes[1][1].set_title('Regression Analysis')

plt.tight_layout()
plt.savefig('statistical_analysis.png', dpi=150, bbox_inches='tight')
plt.close()
```

## Excel Charts (via openpyxl)

```python
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference

wb = Workbook()
ws = wb.active

# Add data
headers = ['Category', 'Q1', 'Q2', 'Q3', 'Q4']
data = [['Sales', 100, 120, 110, 130],
        ['Marketing', 80, 85, 90, 95],
        ['Support', 60, 65, 70, 75]]
ws.append(headers)
for row in data:
    ws.append(row)

# Create bar chart
chart = BarChart()
chart.type = 'col'         # 'bar' for horizontal
chart.grouping = 'clustered'  # or 'stacked', '100Stacked'
chart.title = 'Quarterly Performance'
chart.y_axis.title = 'Amount'
chart.x_axis.title = 'Department'

# Data reference (rows 2-4, cols 2-5)
data_ref = Reference(ws, min_col=2, min_row=1, max_row=4, max_col=5)
cats = Reference(ws, min_col=1, min_row=2, max_row=4)
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats)
chart.shape = 4  # bar shape
chart.width = 15
chart.height = 10

ws.add_chart(chart, 'A10')
wb.save('with_chart.xlsx')
```

## Full Analysis to Report Pipeline

```python
import pandas as pd
import matplotlib.pyplot as plt

def generate_analysis_charts(df, output_dir='./charts'):
    """Generate analysis charts and save as PNG for report embedding"""
    import os
    os.makedirs(output_dir, exist_ok=True)
    
    chart_paths = {}
    
    # 1. Summary bar chart
    fig, ax = plt.subplots(figsize=(10, 6))
    summary = df.groupby('Category')['Value'].sum().sort_values(ascending=False)
    ax.bar(summary.index, summary.values, color='#2196F3')
    ax.set_title('Summary by Category', fontsize=14, fontweight='bold')
    plt.xticks(rotation=45, ha='right')
    plt.tight_layout()
    path = f'{output_dir}/summary.png'
    plt.savefig(path, dpi=150, bbox_inches='tight')
    plt.close()
    chart_paths['summary'] = path
    
    # 2. Trend line chart
    if 'Date' in df.columns:
        fig, ax = plt.subplots(figsize=(10, 6))
        monthly = df.groupby('Date')['Value'].sum()
        ax.plot(monthly.index, monthly.values, 'b-o', linewidth=2)
        ax.set_title('Monthly Trend', fontsize=14, fontweight='bold')
        ax.fill_between(monthly.index, monthly.values, alpha=0.1)
        plt.tight_layout()
        path = f'{output_dir}/trend.png'
        plt.savefig(path, dpi=150, bbox_inches='tight')
        plt.close()
        chart_paths['trend'] = path
    
    return chart_paths

# Usage: after generating charts, embed them in Word doc with ImageRun
# chart_paths = generate_analysis_charts(df)
# Then in docx-js: new ImageRun({ type: 'png', data: fs.readFileSync(chart_paths['summary']), ... })
```

## Chart Type Selection Guide

| Data Type | Best Chart | Notes |
|---|---|---|
| Comparison across categories | Bar chart | Clustered for multi-series |
| Trend over time | Line chart | Add markers for data points |
| Part-to-whole relationship | Pie/Donut chart | ≤7 categories only |
| Distribution | Histogram + KDE | seaborn `histplot` |
| Correlation between 2 vars | Scatter + regression | seaborn `regplot` |
| Outlier detection | Box plot | seaborn `boxplot` |
| Multi-var correlation | Heatmap | seaborn `heatmap` |
| Ranking | Horizontal bar | `ax.barh()` |
| Cumulative distribution | Step line | `ax.plot(drawstyle='steps-post')` |

## Installing Dependencies

```bash
pip install matplotlib seaborn plotly kaleido
# kaleido: required for plotly static image export
# npm install -g vega-lite vega-cli canvas  (alternative for plotly PNG)
```
